from pathlib import Path
import shutil

from django.conf import settings
from django.core.management.base import BaseCommand

from rem_loader.models import ArchivoREM


class Command(BaseCommand):
    help = "Copia los Excel REM incluidos en el repositorio al almacenamiento y actualiza sus registros."

    def handle(self, *args, **options):
        origen = Path(settings.BASE_DIR) / "rems"
        destino = Path(settings.MEDIA_ROOT) / "rem_uploads" / "restaurados"
        destino.mkdir(parents=True, exist_ok=True)
        restaurados = 0
        for archivo in ArchivoREM.objects.all():
            fuente = origen / archivo.nombre_original
            if not fuente.exists():
                self.stdout.write(self.style.WARNING(f"No encontrado: {archivo.nombre_original}"))
                continue
            nombre = f"rem_uploads/restaurados/{fuente.name}"
            destino_archivo = destino / fuente.name
            if not destino_archivo.exists():
                shutil.copy2(fuente, destino_archivo)
            archivo.archivo.name = nombre
            archivo.save(update_fields=["archivo"])
            restaurados += 1
            self.stdout.write(f"OK: {archivo.nombre_original}")
        self.stdout.write(self.style.SUCCESS(f"Archivos REM restaurados: {restaurados}"))
