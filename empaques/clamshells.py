# empaques/clamshells.py
"""
Stock de clamshells de arándano en el almacén de empaque.

Los embarques restan clamshells aunque no haya suficientes: la fruta ya salió y
el embarque tiene que poder capturarse. Lo que sí hacemos es avisar, para que
alguien revise de inmediato qué entrada de campo falta en lugar de enterarse
semanas después por un saldo negativo.
"""
from __future__ import annotations

from decimal import Decimal

from django.db.models import DecimalField, Q, Sum, Value
from django.db.models.functions import Coalesce

from .models import InventoryItem
from .signals import ARANDANO_MAP

_DEC = DecimalField(max_digits=12, decimal_places=2)


def stock_por_sku(skus) -> dict[str, Decimal]:
    """Stock actual (entradas - salidas + ajustes) de cada SKU que exista."""
    filas = (
        InventoryItem.objects
        .filter(sku__in=list(skus))
        .annotate(
            ent=Coalesce(Sum("movements__quantity", filter=Q(movements__type="IN")), Value(0), output_field=_DEC),
            sal=Coalesce(Sum("movements__quantity", filter=Q(movements__type="OUT")), Value(0), output_field=_DEC),
            adj=Coalesce(Sum("movements__quantity", filter=Q(movements__type="ADJ")), Value(0), output_field=_DEC),
        )
        .values_list("sku", "ent", "sal", "adj")
    )
    return {sku: ent - sal + adj for sku, ent, sal, adj in filas}


def avisos_stock_negativo(shipment) -> list[str]:
    """
    Mensajes para los tamaños de clamshell de este embarque que quedaron en
    negativo después de guardarlo. Lista vacía si todo cuadra.
    """
    skus = set()
    for it in shipment.items.select_related("presentation"):
        cfg = ARANDANO_MAP.get(((it.presentation.name if it.presentation else "") or "").strip())
        if cfg:
            skus.add(cfg["sku"])
    if not skus:
        return []

    avisos = []
    for sku, stock in sorted(stock_por_sku(skus).items()):
        if stock < 0:
            avisos.append(
                f"Almacén {sku}: el stock de clamshells quedó en {stock:.0f}. "
                "El embarque se guardó, pero falta registrar la entrada de campo "
                "(Salida con destino Empaque) de esa fruta."
            )
    return avisos
