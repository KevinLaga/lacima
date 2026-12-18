from datetime import date
from decimal import Decimal
from io import StringIO

from django.contrib.auth import get_user_model
from django.core.management import call_command
from django.test import TestCase

from empaques.models import InventoryItem, InventoryMovement, Presentation, Shipment, ShipmentItem

from .almacen_link import movimientos_de_salida, sincronizar_entrada_almacen
from .models import Campo, DestinoSalida, SalidaDia, SalidaItem, Variedad


def _stock(sku):
    item = InventoryItem.objects.filter(sku=sku).first()
    return item.stock if item else 0


class EntradasClamshellsTests(TestCase):
    """Las entradas al almacén siguen a la salida pase lo que pase con ella."""

    def setUp(self):
        self.campo = Campo.objects.create(nombre="Campo 1")
        self.var = Variedad.objects.create(nombre="Biloxi")

    def _salida(self, cs6=0, cs98=0, cs18=0, kg=Decimal("10"), destino=DestinoSalida.EMPAQUE):
        with self.captureOnCommitCallbacks(execute=True):
            s = SalidaDia.objects.create(fecha=date(2026, 12, 1), campo=self.campo, destino=destino)
            SalidaItem.objects.create(salida=s, variedad=self.var, kg=kg,
                                      cs_6oz=cs6, cs_9_8oz=cs98, cs_18oz=cs18)
        return s

    def test_salida_capturada_fuera_de_la_pantalla_suma_al_almacen(self):
        self._salida(cs6=100, cs18=24)
        self.assertEqual(_stock("AR-CS6"), 100)
        self.assertEqual(_stock("AR-CS18"), 24)
        self.assertEqual(_stock("AR-CS98"), 0)

    def test_editar_renglon_ajusta_y_conserva_quien_capturo(self):
        user = get_user_model().objects.create(username="capturista")
        s = self._salida(cs6=100)
        movimientos_de_salida(s.id).update(created_by=user)
        with self.captureOnCommitCallbacks(execute=True):
            it = s.items.get()
            it.cs_6oz = 60
            it.save()
        movs = list(movimientos_de_salida(s.id))
        self.assertEqual(len(movs), 1)
        self.assertEqual(movs[0].quantity, 60)
        self.assertEqual(movs[0].created_by, user)

    def test_cambiar_destino_a_otro_quita_la_entrada(self):
        s = self._salida(cs6=100)
        with self.captureOnCommitCallbacks(execute=True):
            s.destino = DestinoSalida.OTRO
            s.save()
        self.assertEqual(_stock("AR-CS6"), 0)

    def test_borrar_salida_quita_la_entrada(self):
        s = self._salida(cs6=100)
        with self.captureOnCommitCallbacks(execute=True):
            s.delete()
        self.assertFalse(InventoryMovement.objects.exists())

    def test_reconoce_referencia_vieja_y_no_duplica(self):
        with self.captureOnCommitCallbacks(execute=False):
            s = SalidaDia.objects.create(fecha=date(2026, 3, 1), campo=self.campo)
            SalidaItem.objects.create(salida=s, variedad=self.var, kg=1, cs_6oz=50)
        item = InventoryItem.objects.create(sku="AR-CS6", name="x", unit="cs")
        InventoryMovement.objects.create(item=item, date=s.fecha, type="IN", quantity=50,
                                         reference=f"Salida Campo→Empaque (Salida {s.id})")
        self.assertEqual(sincronizar_entrada_almacen(s.id), [])
        self.assertEqual(_stock("AR-CS6"), 50)

    def test_comando_de_sincronizacion_crea_lo_que_falta(self):
        with self.captureOnCommitCallbacks(execute=False):
            s = SalidaDia.objects.create(fecha=date(2026, 3, 1), campo=self.campo)
            SalidaItem.objects.create(salida=s, variedad=self.var, kg=1, cs_9_8oz=36)
        out = StringIO()
        call_command("sincronizar_entradas_clamshells", stdout=out)
        self.assertEqual(_stock("AR-CS98"), 0)  # sin --aplicar no escribe
        call_command("sincronizar_entradas_clamshells", "--aplicar", stdout=out)
        self.assertEqual(_stock("AR-CS98"), 36)

    def test_reporte_de_conciliacion_no_escribe(self):
        self._salida(cs6=12)
        self._salida(cs6=0, kg=Decimal("40"))
        antes = InventoryMovement.objects.count()
        out = StringIO()
        call_command("conciliar_clamshells", stdout=out)
        self.assertEqual(InventoryMovement.objects.count(), antes)
        self.assertIn("con kg pero sin clamshells", out.getvalue())


class AvisoEmbarqueTests(TestCase):
    def test_embarque_sin_stock_se_guarda_y_avisa(self):
        from empaques.clamshells import avisos_stock_negativo

        pres = Presentation.objects.create(name="4.5 LBS (12X6oz)", conversion_factor=1, price=1)
        InventoryItem.objects.create(sku="AR-CS6", name="Arándano Clamshell 6 oz", unit="cs")
        ship = Shipment.objects.create(date=date(2026, 12, 2), tracking_number="T-1")
        ShipmentItem.objects.create(shipment=ship, presentation=pres, size="Jumbo", quantity=2)
        self.assertEqual(_stock("AR-CS6"), -24)
        avisos = avisos_stock_negativo(ship)
        self.assertEqual(len(avisos), 1)
        self.assertIn("-24", avisos[0])

    def test_embarque_con_stock_no_avisa(self):
        from empaques.clamshells import avisos_stock_negativo

        pres = Presentation.objects.create(name="4.5 LBS (12X6oz)", conversion_factor=1, price=1)
        item = InventoryItem.objects.create(sku="AR-CS6", name="x", unit="cs")
        InventoryMovement.objects.create(item=item, date=date(2026, 12, 1), type="IN", quantity=100)
        ship = Shipment.objects.create(date=date(2026, 12, 2), tracking_number="T-2")
        ShipmentItem.objects.create(shipment=ship, presentation=pres, size="Jumbo", quantity=2)
        self.assertEqual(avisos_stock_negativo(ship), [])


class PantallaSalidasTests(TestCase):
    def test_captura_en_pantalla_crea_una_entrada_por_tamano_con_usuario(self):
        from django.urls import reverse

        from .models import ProduccionDia, ProduccionItem

        user = get_user_model().objects.create_superuser("kevin", "", "x")
        self.client.force_login(user)
        campo = Campo.objects.create(nombre="Campo 1")
        var = Variedad.objects.create(nombre="Biloxi")
        with self.captureOnCommitCallbacks(execute=True):
            p = ProduccionDia.objects.create(fecha=date(2026, 12, 1), campo=campo)
            ProduccionItem.objects.create(produccion=p, variedad=var, kg=100, cs_6oz=200)

        data = {
            "fecha": "2026-12-01", "campo": campo.id, "destino": "EMPAQUE",
            "destino_detalle": "", "notas": "",
            "items-TOTAL_FORMS": "1", "items-INITIAL_FORMS": "0",
            "items-MIN_NUM_FORMS": "0", "items-MAX_NUM_FORMS": "1000",
            "items-0-variedad": var.id, "items-0-kg": "10",
            "items-0-cs_6oz": "120", "items-0-cs_9_8oz": "0", "items-0-cs_18oz": "0",
        }
        with self.captureOnCommitCallbacks(execute=True):
            r = self.client.post(reverse("arandano:salidas_create"), data)
        self.assertEqual(r.status_code, 302, getattr(r, "context", None) and r.context["formset"].errors)
        movs = list(InventoryMovement.objects.filter(item__sku="AR-CS6"))
        self.assertEqual(len(movs), 1)
        self.assertEqual(movs[0].quantity, 120)
        self.assertEqual(movs[0].created_by, user)
