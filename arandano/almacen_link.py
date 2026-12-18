"""
Puente entre arándano y el almacén de empaque.

Cuando una salida de campo tiene destino EMPAQUE, las clamshells que viajan
entran al almacén como movimientos de ENTRADA. Aquí vive esa traducción, en un
solo lugar, para que la vista de salidas no cargue con los detalles del almacén
y para que el conteo por campo salga del mismo criterio en todas las pantallas.
"""
from __future__ import annotations

from decimal import Decimal

from .models import DestinoSalida, SalidaDia

# Tamaño de clamshell -> artículo del almacén.
# El orden importa: es el que se usa al mostrar columnas y totales.
SKUS_CLAMSHELL = [
    ("cs_6oz",   "AR-CS6",  "Arándano Clamshell 6 oz"),
    ("cs_9_8oz", "AR-CS98", "Arándano Clamshell 9.8 oz"),
    ("cs_18oz",  "AR-CS18", "Arándano Clamshell 18 oz"),
]

# Prefijo con el que se marcan las entradas que vienen del campo. Sirve para
# reconocerlas después entre todos los movimientos del almacén.
REF_PREFIJO = "Entrada de campo"


def referencia_entrada(salida: SalidaDia) -> str:
    """
    Texto que queda en el movimiento de almacén.

    Lleva el campo por delante: antes sólo decía el id de la salida y no había
    manera de saber de dónde venía la fruta sin ir a buscarla.
    """
    return f"{REF_PREFIJO}: {salida.campo.nombre} (Salida {salida.id})"


def _articulo(sku: str, nombre: str):
    """
    Devuelve el artículo del almacén, creándolo si hace falta.

    Antes esto reventaba con DoesNotExist si alguien borraba o renombraba el
    artículo, y la salida completa se perdía. Vale más crear el artículo que
    tirar la captura del usuario.
    """
    from empaques.models import InventoryItem

    item, _ = InventoryItem.objects.get_or_create(
        sku=sku,
        defaults={
            "name": nombre,
            "unit": "cs",
            "location": "Empaque",
            "min_stock": Decimal("0"),
        },
    )
    return item


# Referencias que ha usado el sistema para las entradas de campo. La primera es
# la de antes del 16 de diciembre de 2026; se reconocen las dos para no duplicar
# entradas viejas al sincronizar.
_PREFIJOS_REFERENCIA = (REF_PREFIJO, "Salida Campo→Empaque")


def movimientos_de_salida(salida_id: int):
    """Movimientos de ENTRADA del almacén que pertenecen a una salida."""
    from django.db.models import Q

    from empaques.models import InventoryMovement

    por_prefijo = Q()
    for p in _PREFIJOS_REFERENCIA:
        por_prefijo |= Q(reference__startswith=p)
    return (InventoryMovement.objects
            .filter(type="IN",
                    item__sku__in=[sku for _, sku, _ in SKUS_CLAMSHELL],
                    reference__endswith=f"(Salida {salida_id})")
            .filter(por_prefijo)
            .select_related("item"))


def clamshells_esperadas(salida: SalidaDia | None) -> dict[str, int]:
    """
    Cuántas clamshells de cada SKU debería haber sumado la salida al almacén.

    Sólo cuenta si el destino es Empaque; cualquier otro destino da cero.
    """
    esperado = {sku: 0 for _, sku, _ in SKUS_CLAMSHELL}
    if salida is None or salida.destino != DestinoSalida.EMPAQUE:
        return esperado
    for it in salida.items.all():
        for campo_cs, sku, _ in SKUS_CLAMSHELL:
            esperado[sku] += int(getattr(it, campo_cs) or 0)
    return esperado


def sincronizar_entrada_almacen(salida_id: int, usuario=None, aplicar=True) -> list[str]:
    """
    Deja las entradas del almacén igual a lo que dice la salida.

    Se puede llamar cuantas veces se quiera: crea lo que falta, corrige la
    cantidad o la fecha si cambiaron y borra lo que sobra (salida borrada, o
    destino que dejó de ser Empaque). Los movimientos que ya están bien no se
    tocan, así se conserva quién los capturó.

    Con aplicar=False no escribe nada; sólo devuelve los cambios que haría.
    """
    salida = (SalidaDia.objects.select_related("campo")
              .prefetch_related("items").filter(pk=salida_id).first())
    esperado = clamshells_esperadas(salida)

    existentes: dict[str, list] = {}
    for m in movimientos_de_salida(salida_id).order_by("id"):
        existentes.setdefault(m.item.sku, []).append(m)

    cambios = []
    for _, sku, nombre in SKUS_CLAMSHELL:
        qty = esperado[sku]
        movs = existentes.get(sku, [])
        actual = sum(int(m.quantity) for m in movs)

        if qty <= 0:
            if movs:
                cambios.append(f"Salida {salida_id} {sku}: quitar entrada de {actual}")
                if aplicar:
                    for m in movs:
                        m.delete()
            continue

        if not movs:
            cambios.append(f"Salida {salida_id} {sku}: crear entrada de {qty}")
            if aplicar:
                from empaques.models import InventoryMovement
                InventoryMovement.objects.create(
                    item=_articulo(sku, nombre),
                    date=salida.fecha,
                    type="IN",
                    quantity=Decimal(qty),
                    reference=referencia_entrada(salida),
                    notes=(salida.notas or "").strip(),
                    created_by=usuario,
                )
            continue

        principal, sobrantes = movs[0], movs[1:]
        if actual != qty or principal.date != salida.fecha or sobrantes:
            cambios.append(f"Salida {salida_id} {sku}: ajustar entrada de {actual} a {qty}")
            if aplicar:
                for m in sobrantes:
                    m.delete()
                principal.quantity = Decimal(qty)
                principal.date = salida.fecha
                principal.save(update_fields=["quantity", "date"])

    return cambios


def programar_sincronizacion(salida_id: int) -> None:
    """
    Sincroniza la salida cuando termine la transacción en curso.

    Al guardar una salida se crean la salida y luego sus renglones, uno por uno;
    esperar al final evita recalcular con la salida a medias. Si la misma salida
    se programa varias veces, las corridas de más no cambian nada porque la
    sincronización es idempotente. Si la transacción se revierte, no corre.
    """
    from django.db import transaction

    transaction.on_commit(lambda: sincronizar_entrada_almacen(salida_id))


def entradas_queryset(desde=None, hasta=None, campo=None):
    """
    Las salidas que cuentan como entradas a empaque, listas para reportar.

    Es la fuente única del conteo: una salida con destino Empaque es una
    entrada. Trae ya los renglones y el campo para no pegarle a la base una vez
    por fila.
    """
    from django.db.models import Prefetch

    from .models import SalidaItem

    qs = (SalidaDia.objects
          .filter(destino=DestinoSalida.EMPAQUE)
          .select_related("campo")
          .prefetch_related(
              Prefetch("items", queryset=SalidaItem.objects.select_related("variedad"))
          )
          .order_by("-fecha", "-id"))

    if desde:
        qs = qs.filter(fecha__gte=desde)
    if hasta:
        qs = qs.filter(fecha__lte=hasta)
    if campo:
        qs = qs.filter(campo=campo)
    return qs


def resumen_por_campo(salidas) -> list[dict]:
    """
    Cuántas entradas llegaron de cada campo y cuántas clamshells traían.

    'Entradas' es el número de salidas recibidas, no la cantidad de piezas: son
    dos preguntas distintas y la pantalla muestra las dos.
    """
    acc: dict[str, dict] = {}
    for s in salidas:
        d = acc.setdefault(s.campo.nombre, {
            "campo": s.campo.nombre,
            "campo_id": s.campo_id,
            "entradas": 0,
            "cs_6oz": 0, "cs_9_8oz": 0, "cs_18oz": 0,
            "kg": Decimal("0"),
            "variedades": set(),
            "ultima": None,
        })
        d["entradas"] += 1
        for it in s.items.all():
            d["cs_6oz"]   += int(it.cs_6oz or 0)
            d["cs_9_8oz"] += int(it.cs_9_8oz or 0)
            d["cs_18oz"]  += int(it.cs_18oz or 0)
            d["kg"]       += Decimal(str(it.kg or 0))
            d["variedades"].add(it.variedad.nombre)
        if d["ultima"] is None or s.fecha > d["ultima"]:
            d["ultima"] = s.fecha

    filas = []
    for d in acc.values():
        d["total_cs"] = d["cs_6oz"] + d["cs_9_8oz"] + d["cs_18oz"]
        d["variedades"] = sorted(d["variedades"])
        filas.append(d)

    filas.sort(key=lambda x: x["total_cs"], reverse=True)
    return filas


def totales(filas_resumen: list[dict]) -> dict:
    """Gran total de la pantalla, a partir del resumen por campo."""
    t = {"entradas": 0, "cs_6oz": 0, "cs_9_8oz": 0, "cs_18oz": 0,
         "total_cs": 0, "kg": Decimal("0"), "campos": len(filas_resumen)}
    for f in filas_resumen:
        for k in ("entradas", "cs_6oz", "cs_9_8oz", "cs_18oz", "total_cs", "kg"):
            t[k] += f[k]
    return t
