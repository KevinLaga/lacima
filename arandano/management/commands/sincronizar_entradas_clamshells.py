"""
Crea o corrige, una sola vez, las entradas de clamshells al almacén que faltan
para las salidas de campo con destino Empaque.

Sin --aplicar sólo muestra lo que haría. Después de aplicarlo, conviene hacer
un ajuste (ADJ) de cada tamaño al conteo físico del almacén.

    python manage.py sincronizar_entradas_clamshells
    python manage.py sincronizar_entradas_clamshells --aplicar
"""
import re

from django.core.management.base import BaseCommand
from django.db import transaction

from arandano.almacen_link import SKUS_CLAMSHELL, sincronizar_entrada_almacen
from arandano.models import DestinoSalida, SalidaDia


class Command(BaseCommand):
    help = "Deja las entradas de clamshells del almacén iguales a las salidas de campo a Empaque."

    def add_arguments(self, parser):
        parser.add_argument("--aplicar", action="store_true",
                            help="Escribe los cambios. Sin esta opción sólo los muestra.")

    def handle(self, *args, aplicar=False, **opts):
        from empaques.models import InventoryMovement

        # Salidas a Empaque, más las que tienen entradas aunque ya no sean a
        # Empaque o ya no existan (para quitar esas entradas).
        ids = set(SalidaDia.objects.filter(destino=DestinoSalida.EMPAQUE).values_list("id", flat=True))
        refs = (InventoryMovement.objects
                .filter(type="IN", item__sku__in=[s for _, s, _ in SKUS_CLAMSHELL],
                        reference__regex=r"\(Salida \d+\)$")
                .values_list("reference", flat=True))
        for r in refs:
            m = re.search(r"\(Salida (\d+)\)$", r)
            if m:
                ids.add(int(m.group(1)))

        cambios = []
        with transaction.atomic():
            for sid in sorted(ids):
                cambios += sincronizar_entrada_almacen(sid, aplicar=aplicar)

        for c in cambios:
            self.stdout.write(c)
        if not cambios:
            self.stdout.write(self.style.SUCCESS("Todo cuadra: no hay entradas que crear ni corregir."))
        elif aplicar:
            self.stdout.write(self.style.SUCCESS(f"{len(cambios)} cambios aplicados."))
        else:
            self.stdout.write(self.style.WARNING(
                f"{len(cambios)} cambios pendientes. Corre de nuevo con --aplicar para escribirlos."))
