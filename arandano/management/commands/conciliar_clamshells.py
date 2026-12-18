"""
Reporte de solo lectura: por qué el stock de clamshells de arándano está como
está. No escribe nada en la base.

    python manage.py conciliar_clamshells
    python manage.py conciliar_clamshells --detalle 50
"""
from decimal import Decimal

from django.core.management.base import BaseCommand
from django.db.models import Sum

from arandano.almacen_link import REF_PREFIJO, SKUS_CLAMSHELL, sincronizar_entrada_almacen
from arandano.models import DestinoSalida, SalidaDia


class Command(BaseCommand):
    help = "Concilia el stock de clamshells del almacén contra salidas de campo y embarques (solo lectura)."

    def add_arguments(self, parser):
        parser.add_argument("--detalle", type=int, default=20,
                            help="Cuántos renglones mostrar en cada lista (20 por omisión).")

    def handle(self, *args, detalle=20, **opts):
        from empaques.models import InventoryItem, Presentation
        from empaques.signals import ARANDANO_MAP

        w = self.stdout.write
        rojo, verde, amarillo = self.style.ERROR, self.style.SUCCESS, self.style.WARNING

        # 1) Saldo por tamaño
        w(self.style.MIGRATE_HEADING("\n1) Saldo por tamaño de clamshell"))
        for _, sku, nombre in SKUS_CLAMSHELL:
            item = InventoryItem.objects.filter(sku=sku).first()
            if not item:
                w(f"  {sku}: no existe el artículo en el almacén.")
                continue
            ent_campo = ent_otro = sal_emb = sal_otro = adj = Decimal("0")
            saldo = Decimal("0")
            minimo, fecha_min, primera_neg = Decimal("0"), None, None
            for m in item.movements.order_by("date", "id"):
                ref = m.reference or ""
                if m.type == "IN":
                    if "(Salida " in ref:
                        ent_campo += m.quantity
                    else:
                        ent_otro += m.quantity
                    saldo += m.quantity
                elif m.type == "OUT":
                    if "mbarque" in ref:
                        sal_emb += m.quantity
                    else:
                        sal_otro += m.quantity
                    saldo -= m.quantity
                else:
                    adj += m.quantity
                    saldo += m.quantity
                if saldo < 0 and primera_neg is None:
                    primera_neg = m.date
                if saldo < minimo:
                    minimo, fecha_min = saldo, m.date
            estilo = rojo if saldo < 0 else verde
            w(f"  {sku} ({nombre})")
            w(f"    Entradas de campo: {ent_campo:.0f}   Otras entradas: {ent_otro:.0f}")
            w(f"    Salidas por embarque: {sal_emb:.0f}   Otras salidas: {sal_otro:.0f}   Ajustes: {adj:+.0f}")
            w(estilo(f"    Stock actual: {saldo:.0f}"))
            if primera_neg:
                w(rojo(f"    Quedó negativo por primera vez el {primera_neg}; el punto más bajo fue {minimo:.0f} el {fecha_min}."))

        # 2) Salidas a Empaque cuyas entradas no cuadran
        w(self.style.MIGRATE_HEADING("\n2) Salidas a Empaque sin entrada correcta en el almacén"))
        ids = SalidaDia.objects.filter(destino=DestinoSalida.EMPAQUE).values_list("id", flat=True)
        pendientes = []
        for sid in ids:
            pendientes += sincronizar_entrada_almacen(sid, aplicar=False)
        if pendientes:
            w(amarillo(f"  {len(pendientes)} diferencias. Se corrigen con: python manage.py sincronizar_entradas_clamshells --aplicar"))
            for c in pendientes[:detalle]:
                w(f"    {c}")
        else:
            w(verde("  Todas las salidas a Empaque tienen su entrada."))

        # 3) Salidas a Empaque que traen kg pero ninguna clamshell
        w(self.style.MIGRATE_HEADING("\n3) Salidas a Empaque con kg pero sin clamshells"))
        solo_kg = (SalidaDia.objects.filter(destino=DestinoSalida.EMPAQUE)
                   .select_related("campo")
                   .annotate(kg=Sum("items__kg"), c6=Sum("items__cs_6oz"),
                             c98=Sum("items__cs_9_8oz"), c18=Sum("items__cs_18oz"))
                   .filter(kg__gt=0, c6=0, c98=0, c18=0)
                   .order_by("-fecha"))
        n = solo_kg.count()
        if n:
            w(amarillo(f"  {n} salidas. Esa fruta no suma clamshells; si se empacó en clamshell en el empaque, "
                       "los embarques la restan sin entrada."))
            for s in solo_kg[:detalle]:
                w(f"    {s.fecha}  {s.campo}  Salida {s.id}  {s.kg:.2f} kg")
        else:
            w(verde("  Ninguna."))

        # 4) Presentaciones de arándano que los embarques no restan
        w(self.style.MIGRATE_HEADING("\n4) Presentaciones de arándano y el almacén"))
        mapeadas = set(ARANDANO_MAP)
        sin_mapa = (Presentation.objects.filter(is_arandano=True)
                    .exclude(name__in=mapeadas).values_list("name", flat=True))
        for nombre in sin_mapa:
            w(amarillo(f"  '{nombre}' es de arándano pero sus embarques no mueven el almacén."))
        existentes = set(Presentation.objects.filter(name__in=mapeadas).values_list("name", flat=True))
        for nombre in sorted(mapeadas - existentes):
            w(amarillo(f"  '{nombre}' está en el mapa de embarques pero no existe con ese nombre exacto."))
        if not sin_mapa and existentes == mapeadas:
            w(verde("  Todas las presentaciones de arándano mueven el almacén."))

        w(f"\nReferencia de entradas de campo: '{REF_PREFIJO}: <campo> (Salida <id>)'.")
        w("Este reporte no cambió nada en la base.")
