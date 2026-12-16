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


def registrar_entrada_almacen(salida: SalidaDia, cs6: int, cs98: int, cs18: int,
                              usuario=None) -> int:
    """
    Suma al almacén las clamshells de una salida con destino Empaque.

    Devuelve cuántos movimientos se crearon (uno por tamaño con cantidad > 0).
    """
    from empaques.models import InventoryMovement

    cantidades = {"cs_6oz": int(cs6 or 0),
                  "cs_9_8oz": int(cs98 or 0),
                  "cs_18oz": int(cs18 or 0)}

    referencia = referencia_entrada(salida)
    notas = (salida.notas or "").strip()
    creados = 0

    for campo_cs, sku, nombre in SKUS_CLAMSHELL:
        qty = cantidades[campo_cs]
        if qty <= 0:
            continue
        InventoryMovement.objects.create(
            item=_articulo(sku, nombre),
            date=salida.fecha,
            type="IN",
            quantity=Decimal(qty),
            reference=referencia,
            notes=notas,
            created_by=usuario,
        )
        creados += 1

    return creados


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
