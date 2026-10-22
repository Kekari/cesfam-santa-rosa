from decimal import Decimal

import openpyxl
from django.core.management.base import BaseCommand, CommandError

from metas.models import IndicadorMeta, MapeoCeldaREM, MetaSanitaria, ProgramaSalud
from rem_loader.analysis import listar_hojas_rem
from rem_loader.models import ArchivoREM


def _texto(valor):
    return str(valor or '').strip().upper()


def detectar_celda_total(hoja):
    """Celda de la columna TOTAL en la primera fila TOTAL de la hoja."""
    filas = list(hoja.iter_rows(min_row=1, max_row=min(hoja.max_row, 120)))
    for indice, fila in enumerate(filas):
        columna_total = next(
            (c.column for c in fila if _texto(c.value) == 'TOTAL' and c.column > 1), None,
        )
        if not columna_total:
            continue
        for fila_datos in filas[indice + 1:indice + 8]:
            if _texto(fila_datos[0].value) == 'TOTAL':
                return fila_datos[columna_total - 1].coordinate
    for fila in filas:
        for celda in fila:
            if isinstance(celda.value, (int, float)) and celda.column > 1:
                return celda.coordinate
    return None


class Command(BaseCommand):
    help = 'Crea un mapeo de celdas por cada hoja REM (REM-A01, REM-A02, ...) usando la celda de totales.'

    def add_arguments(self, parser):
        parser.add_argument('--archivo', type=int, help='ID del ArchivoREM de referencia (por defecto, el más reciente).')

    def handle(self, *args, **options):
        archivos = ArchivoREM.objects.order_by('-ano', '-mes', '-id')
        archivo = archivos.filter(id=options['archivo']).first() if options['archivo'] else archivos.first()
        if not archivo:
            raise CommandError('No hay archivos REM cargados.')

        libro = openpyxl.load_workbook(archivo.archivo.path, data_only=True, read_only=False)
        programa, _ = ProgramaSalud.objects.get_or_create(
            codigo='REM',
            defaults={'nombre': 'Hojas REM', 'es_transversal': True},
        )
        creados = omitidos = 0
        for hoja in listar_hojas_rem(libro):
            codigo = f"REM-{hoja['codigo']}"
            celda = detectar_celda_total(libro[hoja['nombre']])
            if not celda:
                self.stdout.write(f'Sin celda de total: {codigo}')
                omitidos += 1
                continue
            meta, _ = MetaSanitaria.objects.get_or_create(
                codigo=codigo,
                defaults={'nombre': codigo, 'programa': programa, 'meta_esperada': Decimal('1.00')},
            )
            indicador, _ = IndicadorMeta.objects.get_or_create(
                meta=meta, codigo=codigo,
                defaults={'nombre': codigo, 'tipo_formula': 'DIRECTO'},
            )
            _, nuevo = MapeoCeldaREM.objects.get_or_create(
                indicador=indicador, nombre_hoja=hoja['nombre'], ano=archivo.ano,
                defaults={
                    'celda_numerador': celda,
                    'etiqueta_numerador': 'Total',
                    'mes_desde': 1,
                    'mes_hasta': 12,
                    'observacion': 'Generado automáticamente: celda de totales de la hoja.',
                },
            )
            creados += nuevo
        libro.close()
        self.stdout.write(self.style.SUCCESS(f'Mapeos creados: {creados}. Hojas omitidas: {omitidos}.'))
