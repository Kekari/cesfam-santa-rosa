import csv
import hashlib
import re
import unicodedata
from zipfile import BadZipFile
from decimal import Decimal, InvalidOperation
from django.core.cache import cache
from django.db import transaction
from django.shortcuts import render
from django.contrib.auth.decorators import login_required
from django.http import Http404, HttpResponse, HttpResponseRedirect, JsonResponse
from django.db.models import Avg, Q
from django.utils import timezone
from django.urls import reverse
from django.views.decorators.http import require_GET
import openpyxl
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta
from rem_loader.models import (
    RegistroMedicionREM,
    ArchivoREM,
    MetaProgresionREM,
    MetaMensualProgresionREM,
)
from rem_loader.analysis import (
    analizar_archivo,
    listar_hojas_archivo,
)
from auditoria.models import registrar_evento


MESES_REM = [
    (1, 'Enero'), (2, 'Febrero'), (3, 'Marzo'), (4, 'Abril'),
    (5, 'Mayo'), (6, 'Junio'), (7, 'Julio'), (8, 'Agosto'),
    (9, 'Septiembre'), (10, 'Octubre'), (11, 'Noviembre'), (12, 'Diciembre')
]


def _normalizar_rango_rem(value):
    normalized = unicodedata.normalize('NFKD', value)
    return ''.join(
        character for character in normalized
        if not unicodedata.combining(character) and character.isalnum()
    ).upper()


def _rangos_seccion_rem(section_title, section_ranges, all_ranges):
    section_match = re.match(
        r'^SECCI[OÓ]N\s+([A-H])\b',
        unicodedata.normalize('NFKC', section_title).upper(),
    )
    section_code = section_match.group(1) if section_match else ''
    if section_code in {'G', 'H'}:
        return section_ranges
    boundaries = {
        'A': ('MENOSDE4ANOS', '80YMASANOS'),
        'B': ('MENOSDE1MES', '80YMASANOS'),
        'C': ('04ANOS', '80YMASANOS'),
        'D': ('1014ANOS', '1519ANOS'),
        'F': ('1519ANOS', '80YMASANOS'),
    }
    if section_code not in boundaries:
        return []

    start_marker, end_marker = boundaries[section_code]
    candidates = section_ranges or all_ranges
    normalized_ranges = [_normalizar_rango_rem(value) for value in candidates]

    start_index = next(
        (
            index for index, value in enumerate(normalized_ranges)
            if value.startswith(start_marker)
        ),
        None,
    )
    end_index = next(
        (
            index for index, value in enumerate(normalized_ranges)
            if value.startswith(end_marker)
        ),
        None,
    )
    if start_index is None or end_index is None or end_index < start_index:
        return []
    return candidates[start_index:end_index + 1]


@login_required
def dashboard_view(request):
    archivos = ArchivoREM.objects.order_by('-ano', '-mes', '-subido_el', '-id')
    anos_disponibles = list(
        ArchivoREM.objects.values_list('ano', flat=True).distinct().order_by('-ano')
    )
    if not anos_disponibles:
        anos_disponibles = [timezone.now().year]

    raw_ano = request.GET.get('ano', '')
    ano_filtro = int(raw_ano) if raw_ano.isdigit() else anos_disponibles[0]
    if ano_filtro not in anos_disponibles:
        ano_filtro = anos_disponibles[0]

    meses_ano = list(
        archivos.filter(ano=ano_filtro).values_list('mes', flat=True).distinct()
    )
    raw_mes = request.GET.get('mes', '')
    mes_filtro = int(raw_mes) if raw_mes.isdigit() else 0
    if mes_filtro not in meses_ano:
        mes_filtro = max(meses_ano) if meses_ano else 3
    meses_disponibles = [
        (mes, nombre) for mes, nombre in MESES_REM
        if mes in meses_ano
    ]
    if not meses_disponibles:
        meses_disponibles = MESES_REM

    archivo = archivos.filter(ano=ano_filtro, mes=mes_filtro).first()
    hojas = []
    secciones_disponibles = []
    errores_lectura = []
    hoja_seleccionada = request.GET.get('hoja', '')
    seccion_seleccionada = request.GET.get('seccion', '')
    detalle = None

    if archivo:
        if not archivo.archivo.storage.exists(archivo.archivo.name):
            errores_lectura.append(
                f"No existe el archivo guardado para {archivo.nombre_original}."
            )
        else:
            try:
                hojas = _hojas_permitidas(request, archivo)
            except (OSError, BadZipFile, InvalidFileException) as exc:
                errores_lectura.append(f"No se pudo leer {archivo.nombre_original}: {exc}")

    codigos_hojas = {hoja['codigo'] for hoja in hojas}
    if hoja_seleccionada and hoja_seleccionada not in codigos_hojas:
        raise Http404("La hoja REM seleccionada no existe en el archivo del período.")
    if not hoja_seleccionada and hojas:
        hoja_seleccionada = hojas[0]['codigo']

    if archivo and hoja_seleccionada and not errores_lectura:
        try:
            detalle = _analizar_sin_totales(archivo, hoja_seleccionada)
        except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
            errores_lectura.append(f"No se pudo analizar {archivo.nombre_original}: {exc}")

    if detalle:
        secciones_hoja = [
            {
                'titulo': seccion['titulo'],
                'tipos_control': list(dict.fromkeys(
                    fila['tipo_control']
                    for tabla in seccion['tablas']
                    for fila in tabla['filas']
                )),
            }
            for seccion in detalle['secciones']
        ]
        controles_con_meta = set(
            MetaMensualProgresionREM.objects.filter(
                ano=ano_filtro,
                mes=mes_filtro,
                hoja=hoja_seleccionada,
            ).values_list('seccion', 'tipo_control')
        )
        secciones_disponibles = [
            {
                'titulo': seccion['titulo'],
                'tipos_control': [
                    tipo_control for tipo_control in seccion['tipos_control']
                    if (seccion['titulo'], tipo_control) in controles_con_meta
                ],
            }
            for seccion in secciones_hoja
            if any(
                (seccion['titulo'], tipo_control) in controles_con_meta
                for tipo_control in seccion['tipos_control']
            )
        ]
        if seccion_seleccionada and seccion_seleccionada not in {
            seccion['titulo'] for seccion in secciones_disponibles
        }:
            raise Http404("La sección seleccionada no existe en la hoja REM.")

    mediciones = _construir_avances_rem(
        detalle,
        ano_filtro,
        mes_filtro,
        hoja_seleccionada,
        seccion_seleccionada,
    )
    total_indicadores = len(mediciones)
    cumplidas_count = sum(item['cumplida'] for item in mediciones)
    en_riesgo_count = sum(item['en_riesgo'] for item in mediciones)
    no_cumplidas_count = total_indicadores - cumplidas_count - en_riesgo_count
    promedio_cumplimiento = round(
        sum((item['porcentaje'] for item in mediciones), Decimal('0'))
        / total_indicadores,
        1,
    ) if total_indicadores else 0
    tasa_cumplimiento = round(cumplidas_count / total_indicadores * 100, 1) if total_indicadores else 0

    tendencia_labels = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic']
    tendencia_valores = [None] * 12

    return render(request, 'reportes/dashboard.html', {
        'mediciones': mediciones,
        'total_indicadores': total_indicadores,
        'cumplidas_count': cumplidas_count,
        'en_riesgo_count': en_riesgo_count,
        'no_cumplidas_count': no_cumplidas_count,
        'promedio_cumplimiento': promedio_cumplimiento,
        'tasa_cumplimiento': tasa_cumplimiento,
        'anos_disponibles': anos_disponibles,
        'meses_lista': meses_disponibles,
        'ano_filtro': ano_filtro,
        'mes_filtro': mes_filtro,
        'hojas': hojas,
        'hoja_seleccionada': hoja_seleccionada,
        'secciones_disponibles': secciones_disponibles,
        'seccion_seleccionada': seccion_seleccionada,
        'archivo_seleccionado': archivo,
        'errores_lectura': errores_lectura,
        'tendencia_labels': tendencia_labels,
        'tendencia_valores': tendencia_valores,
    })


@login_required
@require_GET
def dashboard_tendencia_view(request):
    raw_ano = request.GET.get('ano', '')
    hoja = request.GET.get('hoja', '').strip()
    seccion = request.GET.get('seccion', '')
    if not raw_ano.isdigit() or not hoja:
        return JsonResponse({'error': 'Año y hoja REM son obligatorios.'}, status=400)

    ano = int(raw_ano)
    if not _codigo_hoja_permitido(request, hoja):
        raise Http404("La hoja REM seleccionada no está disponible.")

    archivos_por_mes = {}
    for archivo in ArchivoREM.objects.filter(ano=ano).order_by(
        'mes', '-subido_el', '-id',
    ):
        archivos_por_mes.setdefault(archivo.mes, archivo)

    if not archivos_por_mes:
        return JsonResponse({'tendencia_valores': [None] * 12, 'errores_lectura': []})

    existencia_archivos = {}
    errores_storage = {}
    for mes, archivo in archivos_por_mes.items():
        try:
            existencia_archivos[mes] = bool(
                archivo.archivo
                and archivo.archivo.storage.exists(archivo.archivo.name)
            )
        except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
            existencia_archivos[mes] = False
            errores_storage[mes] = str(exc)

    metas_revision = tuple(
        (mes, titulo, tipo, str(valor))
        for mes, titulo, tipo, valor in MetaMensualProgresionREM.objects.filter(
            ano=ano,
            hoja=hoja,
        ).order_by('mes', 'seccion', 'tipo_control').values_list(
            'mes', 'seccion', 'tipo_control', 'valor_meta',
        )
    )
    archivos_revision = tuple(
        (
            mes,
            archivo.id,
            archivo.archivo.name if archivo.archivo else '',
            archivo.subido_el.isoformat() if archivo.subido_el else '',
            existencia_archivos[mes],
        )
        for mes, archivo in archivos_por_mes.items()
    )
    revision = repr((ano, hoja, seccion, archivos_revision, metas_revision))
    cache_key = 'dashboard-trend-v1:' + hashlib.sha256(
        revision.encode('utf-8')
    ).hexdigest()

    if not errores_storage:
        tendencia_cacheada = cache.get(cache_key)
        if tendencia_cacheada is not None:
            return JsonResponse(tendencia_cacheada)

    tendencia_valores = [None] * 12
    errores_lectura = []
    fallo_lectura = False
    for mes, archivo in archivos_por_mes.items():
        if not existencia_archivos[mes]:
            if mes in errores_storage:
                error = errores_storage[mes]
            else:
                error = f"No existe el archivo guardado para {archivo.nombre_original}."
            errores_lectura.append(
                f"No se pudo calcular la tendencia de {archivo.nombre_original}: {error}"
            )
            continue

        try:
            hojas_mes = _hojas_permitidas(request, archivo)
            if hoja not in {item['codigo'] for item in hojas_mes}:
                continue
            detalle_mes = _analizar_sin_totales(archivo, hoja)
            datos_mes = _construir_avances_rem(
                detalle_mes,
                ano,
                mes,
                hoja,
                seccion,
            )
        except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
            fallo_lectura = True
            errores_lectura.append(
                f"No se pudo calcular la tendencia de {archivo.nombre_original}: {exc}"
            )
            continue

        if datos_mes:
            promedio_mes = sum(
                (item['porcentaje'] for item in datos_mes), Decimal('0')
            ) / len(datos_mes)
            tendencia_valores[mes - 1] = round(float(promedio_mes), 1)

    respuesta = {
        'tendencia_valores': tendencia_valores,
        'errores_lectura': errores_lectura,
    }
    if not errores_storage and not fallo_lectura:
        cache.set(cache_key, respuesta, timeout=60 * 60)

    return JsonResponse(respuesta)


def _construir_avances_rem(detalle, ano, mes, hoja, seccion_filtro=''):
    if not detalle:
        return []

    metas = {
        (meta.seccion, meta.tipo_control): meta
        for meta in MetaMensualProgresionREM.objects.filter(
            ano=ano,
            mes=mes,
            hoja=hoja,
        )
    }
    avances = []
    for seccion in detalle['secciones']:
        if seccion_filtro and seccion['titulo'] != seccion_filtro:
            continue
        tipos_control = dict.fromkeys(
            fila['tipo_control']
            for tabla in seccion['tablas']
            for fila in tabla['filas']
        )
        for tipo_control in tipos_control:
            meta = metas.get((seccion['titulo'], tipo_control))
            if not meta:
                continue
            total = _total_seccion_control_rem(detalle, seccion['titulo'], tipo_control)
            porcentaje = total / meta.valor_meta * Decimal('100')
            cumplida = porcentaje >= Decimal('100')
            en_riesgo = not cumplida and porcentaje >= Decimal('85')
            avances.append({
                'seccion': seccion['titulo'],
                'tipo_control': tipo_control,
                'total': total,
                'meta': meta.valor_meta,
                'porcentaje': porcentaje,
                'ancho_avance': min(float(porcentaje), 100),
                'cumplida': cumplida,
                'en_riesgo': en_riesgo,
            })
    return avances


def _datos_dashboard_jefatura(request, perfil):
    programas = ProgramaSalud.objects.filter(activo=True)
    programa_asignado = perfil.programa_asignado
    if programa_asignado:
        programas = programas.filter(
            Q(id=programa_asignado.id) | Q(es_transversal=True)
        )
    else:
        programas = programas.filter(es_transversal=True)
    programas_ids = list(programas.values_list('id', flat=True))

    anos_disponibles = list(
        RegistroMedicionREM.objects.values_list('ano', flat=True)
        .distinct().order_by('-ano')
    ) or [2026, 2025]
    raw_ano = request.GET.get('ano', '')
    ano = int(raw_ano) if raw_ano.isdigit() else anos_disponibles[0]
    if ano not in anos_disponibles:
        ano = anos_disponibles[0]
    raw_mes = request.GET.get('mes', '')
    mes = int(raw_mes) if raw_mes.isdigit() else 3
    if not 1 <= mes <= 12:
        mes = 3

    default_programa = str(programa_asignado.id) if programa_asignado else ''
    programa_raw = request.GET.get('programa', default_programa)
    permitted_ids = {str(programa_id) for programa_id in programas_ids}
    programa = programa_raw if programa_raw in permitted_ids else default_programa

    mediciones = RegistroMedicionREM.objects.filter(
        ano=ano,
        mes=mes,
    ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')
    if programa:
        mediciones = mediciones.filter(indicador__meta__programa_id=programa)
    else:
        mediciones = mediciones.filter(indicador__meta__programa_id__in=programas_ids)

    total = mediciones.count()
    cumplidas = mediciones.filter(cumplida=True).count()
    en_riesgo = mediciones.filter(en_riesgo=True).count()
    no_cumplidas = max(total - cumplidas - en_riesgo, 0)
    promedio = mediciones.aggregate(avg=Avg('porcentaje_cumplimiento'))['avg'] or 0

    chart_labels = [
        f"{item.indicador.codigo}: {item.indicador.meta.nombre[:25]}..."
        for item in mediciones
    ]
    chart_obtenido = [float(item.resultado_calculado) for item in mediciones]
    chart_meta = [float(item.meta_esperada) for item in mediciones]
    tendencia = []
    for mes_idx in range(1, 13):
        qs_mes = RegistroMedicionREM.objects.filter(ano=ano, mes=mes_idx)
        if programa:
            qs_mes = qs_mes.filter(indicador__meta__programa_id=programa)
        else:
            qs_mes = qs_mes.filter(indicador__meta__programa_id__in=programas_ids)
        promedio_mes = qs_mes.aggregate(avg=Avg('porcentaje_cumplimiento'))['avg']
        tendencia.append(round(float(promedio_mes), 1) if promedio_mes is not None else None)

    return {
        'mediciones': mediciones,
        'total_indicadores': total,
        'cumplidas_count': cumplidas,
        'en_riesgo_count': en_riesgo,
        'no_cumplidas_count': no_cumplidas,
        'promedio_cumplimiento': round(promedio, 1),
        'tasa_cumplimiento': round(cumplidas / total * 100, 1) if total else 0,
        'programas': programas,
        'anos_disponibles': anos_disponibles,
        'meses_lista': MESES_REM,
        'ano_filtro': ano,
        'mes_filtro': mes,
        'programa_filtro': int(programa) if programa else None,
        'chart_labels': chart_labels,
        'chart_obtenido': chart_obtenido,
        'chart_meta': chart_meta,
        'tendencia_labels': ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'],
        'tendencia_valores': tendencia,
    }


def _dashboard_jefatura_view(request, perfil):
    return render(
        request,
        'reportes/dashboard_jefatura.html',
        _datos_dashboard_jefatura(request, perfil),
    )


def _codigo_hoja_permitido(request, codigo):
    perfil = getattr(request.user, 'perfil', None)
    if request.user.is_superuser or not (perfil and perfil.es_jefe_programa):
        return True
    programa = perfil.programa_asignado
    if not programa or not programa.codigo.startswith('REM-'):
        return False
    codigo_hoja = programa.codigo[len('REM-'):]
    return codigo == codigo_hoja


def _hojas_permitidas(request, archivo):
    """Hojas REM visibles: un jefe de programa solo ve la hoja de su programa (REM-<hoja>)."""
    hojas = listar_hojas_archivo(archivo)
    return [
        hoja for hoja in hojas
        if _codigo_hoja_permitido(request, hoja['codigo'])
    ]


SECCIONES_A03 = {
    'A.1', 'A.2', 'A.3', 'A.4', 'A.5', 'A.6', 'B.1', 'B.2', 'B.3', 'C',
    'D.1', 'D.2', 'D.3', 'D.4', 'D.5', 'D.6', 'D.6.1', 'D.7',
    'E', 'F', 'F.1', 'G', 'H', 'I', 'J',
}


def _analizar_sin_totales(archivo, hoja):
    """Análisis para metas/progresión: en A02 la fila TOTAL y las celdas de control no son metas."""
    detalle = analizar_archivo(archivo, hoja)
    if hoja == 'A02':
        for seccion in detalle['secciones']:
            for tabla in seccion['tablas']:
                tabla['filas'] = [
                    fila for fila in tabla['filas']
                    if fila['tipo_control'].strip()
                    and fila['tipo_control'].strip().upper() != 'TOTAL'
                    and not fila['tipo_control'].strip().replace('.', '', 1).isdigit()
                ]
    return detalle


def _normalizar_texto_a04(value):
    if not isinstance(value, str):
        return ''
    normalized = unicodedata.normalize('NFKD', value)
    return ''.join(
        character for character in normalized
        if not unicodedata.combining(character)
    ).upper().strip()


def _numero_a04(value):
    if isinstance(value, (int, float, Decimal)):
        return format(Decimal(str(value)).normalize(), 'f')
    return '0'


def _universo_a02(detalle):
    """Totales únicos (Ambos Sexos, Hombres, Mujeres) de EMP realizados: fila TOTAL de la sección A."""
    for seccion in detalle['secciones']:
        for tabla in seccion['tablas']:
            for fila in tabla['filas']:
                if fila['tipo_control'].strip().upper() == 'TOTAL':
                    return {
                        'ambos': fila.get('total') or '0',
                        'hombres': fila.get('masculino_total') or '0',
                        'mujeres': fila.get('femenino_total') or '0',
                    }
    return {'ambos': '0', 'hombres': '0', 'mujeres': '0'}


def _universo_a04(tabla, titulo_seccion, archivo=None):
    """Calcula valores únicos por el bloque real de cada sección REM-A04."""
    matriz = _matriz_a02(tabla, None)
    codigo_seccion = re.match(
        r'^SECCI[ÓO]N\s+([A-Z])\b',
        unicodedata.normalize('NFKC', titulo_seccion).upper(),
    )
    codigo = codigo_seccion.group(1) if codigo_seccion else ''

    filas_totales = [
        fila for fila in tabla['filas']
        if fila['tipo_control'].strip().upper() == 'TOTAL'
    ]
    if codigo == 'A' and filas_totales:
        fila_total = filas_totales[0]
        ambos = fila_total.get('total') or '0'
        hombres = fila_total.get('masculino_total') or '0'
        mujeres = fila_total.get('femenino_total') or '0'
    elif codigo == 'F':
        fila_total = next(
            (fila for fila in tabla['filas'] if fila['tipo_control'].strip().upper() == 'TOTAL'),
            None,
        )
        ambos = fila_total.get('total') if fila_total else '0'
        hombres = fila_total.get('masculino_total') if fila_total else '0'
        mujeres = fila_total.get('femenino_total') if fila_total else '0'
    elif codigo == 'D':
        filas_resumen = (tabla.get('filas_adicionales') or [])[:3]
        ambos = _sumar_valores([fila.get('ambos') for fila in filas_resumen])
        hombres = _sumar_valores([fila.get('hombres') for fila in filas_resumen])
        mujeres = _sumar_valores([fila.get('mujeres') for fila in filas_resumen])
        pueblos_directos = None
        migrantes_directos = None
        if archivo is not None:
            try:
                with archivo.archivo.open('rb') as source:
                    workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
                    try:
                        hoja = workbook['A04'] if 'A04' in workbook.sheetnames else None
                        if hoja is not None:
                            rows = list(hoja.iter_rows(values_only=True))
                            inicio = next(
                                (
                                    i for i, row in enumerate(rows)
                                    if row and isinstance(row[0], str)
                                    and (
                                        _normalizar_texto_a04(row[0]).startswith('SECCION D')
                                        or ' D:' in str(row[0]).upper()
                                    )
                                ),
                                None,
                            )
                            if inicio is not None:
                                direct_rows = []
                                for row in rows[inicio + 1:]:
                                    if not row or not isinstance(row[0], str):
                                        continue
                                    label = _normalizar_texto_a04(row[0])
                                    if label.startswith('HORARIO CONTINUADO'):
                                        direct_rows.append(row)
                                    elif direct_rows and label.startswith(('MEDICO/A', 'MEDICO')):
                                        direct_rows.append(row)
                                    elif direct_rows and label.startswith('OTROS PROFESIONALES'):
                                        direct_rows.append(row)
                                        break
                                ambos = _sumar_valores([_numero_a04(row[1]) for row in direct_rows])
                                hombres = _sumar_valores([_numero_a04(row[2]) for row in direct_rows])
                                mujeres = _sumar_valores([_numero_a04(row[3]) for row in direct_rows])
                                pueblos_directos = _sumar_valores([_numero_a04(row[22]) for row in direct_rows])
                                migrantes_directos = _sumar_valores([_numero_a04(row[23]) for row in direct_rows])
                    finally:
                        workbook.close()
            except (OSError, BadZipFile, InvalidFileException):
                pass
    else:
        hombres = _sumar_valores([fila['hombres'] for fila in matriz['filas']])
        mujeres = _sumar_valores([fila['mujeres'] for fila in matriz['filas']])
        ambos = _sumar_valores([hombres, mujeres])

    if ambos == '0':
        ambos = '0'
    if hombres == '0':
        hombres = '0'
    if mujeres == '0':
        mujeres = '0'

    campos = {
        'campana_invierno': '0',
        'mejor_ninez': '0',
        'sename': '0',
        'migrantes': '0',
        'pueblos_originarios': '0',
        'identidad_trans_masculino': '0',
        'identidad_no_binario': '0',
        'personas_discapacidad': '0',
        'espacios_amigables': '0',
        'gestantes': '0',
        'post_parto': '0',
        'pueblos_no_originarios': '0',
        'despacho_cerrada': '0',
        'despacho_abierta': '0',
        'despacho_urgencia': '0',
        'beneficiarios': '0',
    }
    filas_adicionales = tabla.get('filas_adicionales') or []
    if codigo == 'A':
        fuentes = [
            fila for fila in filas_adicionales
            if fila.get('tipo_control', '').strip().upper() == 'TOTAL'
        ] or filas_adicionales[:1]
    elif codigo == 'D':
        fuentes = [
            fila for fila in filas_adicionales
            if fila.get('tipo_control', '').strip().upper() in {
                'HORARIO CONTINUADO',
                'SABADO, DOMINGO O FESTIVO',
                'SÁBADO, DOMINGO O FESTIVO',
            }
        ]
    elif codigo == 'F':
        fuentes = filas_adicionales
    elif codigo == 'G':
        fuentes = []
        tipos_vistos = set()
        for fila in tabla['filas']:
            tipo = fila.get('tipo_control', '')
            if tipo not in tipos_vistos:
                tipos_vistos.add(tipo)
                fuentes.append(fila)
    elif codigo == 'I':
        for fila in tabla['filas']:
            tipo = fila.get('tipo_control', '').upper()
            if tipo == 'ATENCION CERRADA' or tipo == 'ATENCION CERRADA ':
                campos['despacho_cerrada'] = fila.get('despacho_total') or '0'
            elif tipo == 'ATENCION ABIERTA' or tipo == 'ATENCION ABIERTA ':
                campos['despacho_abierta'] = fila.get('despacho_total') or '0'
            elif tipo == 'URGENCIA':
                campos['despacho_urgencia'] = fila.get('despacho_total') or '0'
        fuentes = []
    elif codigo == 'K':
        fuentes = tabla.get('filas_adicionales') or []
    else:
        fuentes = filas_adicionales

    for campo in campos:
        valores = [
            fila.get(campo)
            for fila in fuentes
            if fila.get(campo) not in (None, '0')
        ]
        campos[campo] = _sumar_valores(valores) if valores else '0'
        if campos[campo] == '0':
            campos[campo] = '0'

    if codigo == 'D':
        if pueblos_directos is not None:
            campos['pueblos_originarios'] = pueblos_directos
        if migrantes_directos is not None:
            campos['migrantes'] = migrantes_directos

    campos['identidad_genero'] = _sumar_valores([
        campos['identidad_trans_masculino'],
        campos['identidad_no_binario'],
    ])
    if campos['identidad_genero'] == '0':
        campos['identidad_genero'] = '0'

    return {
        'ambos': ambos,
        'hombres': hombres,
        'mujeres': mujeres,
        'seccion_codigo': codigo,
        'con_a04': codigo not in {'E', 'H'},
        **campos,
    }


def _sumar_valores(valores):
    numeros = []
    for valor in valores:
        try:
            numeros.append(Decimal(valor))
        except (InvalidOperation, TypeError):
            continue
    if not numeros:
        return '0'
    return format(sum(numeros, Decimal('0')).normalize(), 'f')


def _matriz_a02(tabla, universo):
    """Una fila por profesional / estado, con Ambos Sexos, Hombres, Mujeres y Hombres/Mujeres por rango etario."""
    rangos = list(dict.fromkeys(fila['rango_etario'] for fila in tabla['filas']))
    adicionales_por_tipo = {}
    for fila_adicional in tabla.get('filas_adicionales', []):
        tipo = str(fila_adicional.get('tipo_control') or '').strip()
        profesional = str(fila_adicional.get('profesional') or '').strip()
        adicionales_por_tipo[(tipo, profesional)] = fila_adicional
        adicionales_por_tipo.setdefault(tipo, fila_adicional)
    categorias = {}
    for fila in tabla['filas']:
        nombre = fila['tipo_control'].strip()
        # Celdas sueltas de la hoja (por ejemplo códigos numéricos) no son categorías.
        if not nombre or nombre.replace('.', '', 1).isdigit() or nombre.upper() == 'TOTAL':
            continue
        adicional = (
            adicionales_por_tipo.get((nombre, str(fila.get('profesional') or '').strip()))
            or adicionales_por_tipo.get(nombre)
            or adicionales_por_tipo.get(str(fila.get('profesional') or '').strip())
            or {}
        )
        categoria = categorias.setdefault(nombre, {
            'nombre': nombre,
            'actividad': fila.get('actividad', ''),
            'resultado': fila.get('resultado', ''),
            'ambos': fila.get('total') or '0',
            'hombres': fila.get('masculino_total') or '0',
            'mujeres': fila.get('femenino_total') or '0',
            'pueblos_originarios': (
                adicional.get('pueblos_originarios')
                or fila.get('pueblos_originarios')
                or '0'
            ),
            'migrantes': (
                adicional.get('migrantes')
                or fila.get('migrantes')
                or '0'
            ),
            'adicionales': {},
            'rangos': {},
        })
        categoria['rangos'][fila['rango_etario']] = (
            (fila.get('total_rango') or '0',)
            if fila.get('sin_sexo') or fila.get('rango_simple') else
            (
                fila.get('masculino_rango') if fila.get('masculino_rango') is not None else '0',
                fila.get('femenino_rango') if fila.get('femenino_rango') is not None else '0',
            )
        )
    sin_sexo = any(fila_t.get('sin_sexo') for fila_t in tabla['filas'])
    simples = {
        fila_t['rango_etario'] for fila_t in tabla['filas']
        if fila_t.get('sin_sexo') or fila_t.get('rango_simple')
    }
    filas = []
    for categoria in categorias.values():
        categoria['valores_rangos'] = [
            categoria['rangos'].get(rango, ('0',) if rango in simples else ('0', '0'))
            for rango in rangos
        ]
        adicional = (
            adicionales_por_tipo.get((categoria['nombre'], ''))
            or adicionales_por_tipo.get(categoria['nombre'])
            or {}
        )
        for key, value in adicional.items():
            if key not in {
                'tipo_control', 'profesional', 'ambos', 'hombres', 'mujeres',
                'valores_columnas',
            }:
                categoria['adicionales'][key] = value or '0'
        filas.append(categoria)
    etiquetas_adicionales = {
        'mejor_ninez': 'Mejor Niñez',
        'sename': 'SENAME',
        'migrantes': 'Migrantes',
        'pueblos_originarios': 'Pueblos Originarios',
        'identidad_trans_masculino': 'Transmasculino',
        'identidad_no_binario': 'No binarie',
        'personas_discapacidad': 'Personas con discapacidad',
        'espacios_amigables': 'Espacios Amigables/Adolescentes',
        'gestantes': 'Gestantes',
        'post_parto': 'Post parto',
        'pueblos_no_originarios': 'Pueblos No Originarios',
        'despacho_cerrada': 'Despacho total Atención Cerrada',
        'despacho_abierta': 'Despacho total Atención Abierta',
        'despacho_urgencia': 'Despacho total Urgencia',
        'beneficiarios': 'Beneficiarios',
        'campana_invierno': 'Campaña de invierno',
        'cambio_metodo': 'Cambio de método',
    }
    orden_adicionales = [
        'gestantes', 'post_parto', 'pueblos_originarios', 'pueblos_no_originarios',
        'migrantes', 'mejor_ninez', 'sename', 'identidad_trans_masculino',
        'identidad_no_binario', 'personas_discapacidad', 'espacios_amigables',
        'despacho_cerrada', 'despacho_abierta', 'despacho_urgencia',
        'beneficiarios', 'campana_invierno', 'cambio_metodo',
    ]
    claves_presentes = {
        key
        for fila in filas
        for key in fila['adicionales']
    }
    columnas_adicionales = [
        {'key': key, 'label': etiquetas_adicionales[key]}
        for key in orden_adicionales
        if key in claves_presentes
    ]
    for fila in filas:
        fila['valores_adicionales'] = [
            fila['adicionales'].get(columna['key'], '0')
            for columna in columnas_adicionales
        ]
    con_actividad = any(fila_t.get('resultado') for fila_t in tabla['filas'])
    con_demograficos = (
        any(fila_t.get('tiene_origen') for fila_t in tabla['filas'])
        or bool(claves_presentes.intersection({'pueblos_originarios', 'migrantes'}))
    )
    if con_actividad:
        conteos_actividad = {}
        for fila in filas:
            actividad = fila.get('actividad') or ''
            conteos_actividad[actividad] = conteos_actividad.get(actividad, 0) + 1
        actividad_anterior = None
        for fila in filas:
            actividad = fila.get('actividad') or ''
            if actividad != actividad_anterior:
                fila['mostrar_actividad'] = True
                fila['actividad_rowspan'] = conteos_actividad[actividad]
                actividad_anterior = actividad
            else:
                fila['mostrar_actividad'] = False
                fila['actividad_rowspan'] = 1
    return {
        'universo': universo,
        'rangos': rangos,
        'rangos_info': [{'nombre': r, 'doble': r not in simples} for r in rangos],
        'filas': filas,
        'total_en_tabla': True,
        'sin_total': False,
        'sin_sexo': sin_sexo,
        'con_actividad': con_actividad,
        'con_demograficos': con_demograficos,
        'columnas_adicionales': columnas_adicionales,
    }


def _universo_a01(tabla):
    """Resume los totales por sexo de una tabla A01 con el formato A02."""
    hombres = _sumar_valores([
        fila.get('masculino_total') for fila in tabla.get('filas', [])
    ])
    mujeres = _sumar_valores([
        fila.get('femenino_total') for fila in tabla.get('filas', [])
    ])
    ambos = _sumar_valores([
        fila.get('total') for fila in tabla.get('filas', [])
    ])
    return {
        'ambos': ambos,
        'hombres': hombres,
        'mujeres': mujeres,
        'con_origen': False,
        'con_a04': False,
    }


def _matriz_rem_a01_seccion_a(tabla):
    """Matriz de la sección A: profesional, Total y rangos simples sin columnas por sexo."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(
        fila.get('rango_etario')
        for fila in filas_origen
        if fila.get('rango_etario') and fila.get('rango_etario') != 'Sin desglose etario'
    ))
    grupos = {}
    for fila in filas_origen:
        tipo = str(fila.get('tipo_control') or '').strip()
        profesional = str(fila.get('profesional') or '').strip()
        if not tipo or tipo.upper() == 'TOTAL' or tipo.replace('.', '', 1).isdigit():
            continue
        clave = (tipo, profesional)
        grupo = grupos.setdefault(clave, {
            'tipo_control': tipo,
            'profesional': profesional or '0',
            'total': fila.get('total') or '0',
            'rangos': {},
        })
        grupo['total'] = fila.get('total') or grupo['total']
        rango = fila.get('rango_etario')
        if rango:
            grupo['rangos'][rango] = (
                fila.get('total_rango')
                or fila.get('total')
                or '0'
            )

    filas = []
    for grupo in grupos.values():
        filas.append({
            'tipo_control': grupo['tipo_control'],
            'profesional': grupo['profesional'],
            'total': grupo['total'],
            'valores_rangos': [
                (grupo['rangos'].get(rango, '0'),)
                for rango in rangos
            ],
        })

    conteos_por_tipo = {}
    for fila in filas:
        conteos_por_tipo[fila['tipo_control']] = (
            conteos_por_tipo.get(fila['tipo_control'], 0) + 1
        )
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos_por_tipo[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1

    return {
        'rangos': rangos,
        'rangos_info': [{'nombre': rango, 'doble': False} for rango in rangos],
        'filas': filas,
        'total_en_tabla': True,
        'sin_total': False,
        'sin_sexo': True,
        'con_profesional': True,
    }


def _matriz_rem_a01_seccion_b(tabla):
    """Matriz de la sección B: profesionales anidados y datos totales, etarios y adicionales."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(
        fila.get('rango_etario')
        for fila in filas_origen
        if fila.get('rango_etario') and fila.get('rango_etario') != 'Sin desglose etario'
    ))
    adicionales = {
        (str(fila.get('tipo_control') or '').strip(), str(fila.get('profesional') or '').strip()):
        fila
        for fila in tabla.get('filas_adicionales', [])
    }
    grupos = {}
    for fila in filas_origen:
        tipo = str(fila.get('tipo_control') or '').strip()
        profesional = str(fila.get('profesional') or '').strip()
        if not tipo or tipo.upper() == 'TOTAL' or tipo.replace('.', '', 1).isdigit():
            continue
        clave = (tipo, profesional)
        grupo = grupos.setdefault(clave, {
            'tipo_control': tipo,
            'profesional': profesional or '0',
            'total': fila.get('total') or '0',
            'hombres': '0',
            'mujeres': '0',
            'rangos': {},
        })
        grupo['total'] = fila.get('total') or grupo['total']
        fila_adicional = adicionales.get(clave)
        if fila_adicional:
            grupo['hombres'] = fila_adicional.get('masculino_total') or '0'
            grupo['mujeres'] = fila_adicional.get('femenino_total') or '0'
            grupo['adicionales'] = {
                'control_padre_menor_1': fila_adicional.get('control_padre_34') or '0',
                'control_padre_1_a_3': fila_adicional.get('control_padre_35') or '0',
                'sename': fila_adicional.get('sename') or '0',
                'mejor_ninez': fila_adicional.get('mejor_ninez') or '0',
                'pueblos_originarios': fila_adicional.get('pueblos_originarios') or '0',
                'migrantes': fila_adicional.get('migrantes') or '0',
            }
        grupo['rangos'][fila.get('rango_etario')] = (
            fila.get('total_rango') or '0'
        )

    filas = []
    for grupo in grupos.values():
        filas.append({
            'tipo_control': grupo['tipo_control'],
            'profesional': grupo['profesional'],
            'total': grupo['total'],
            'hombres': grupo['hombres'],
            'mujeres': grupo['mujeres'],
            'valores_rangos': [
                (grupo['rangos'].get(rango, '0'),)
                for rango in rangos
            ],
            'adicionales': grupo.get('adicionales', {
                'control_padre_menor_1': '0',
                'control_padre_1_a_3': '0',
                'sename': '0',
                'mejor_ninez': '0',
                'pueblos_originarios': '0',
                'migrantes': '0',
            }),
        })

    conteos_por_tipo = {}
    for fila in filas:
        conteos_por_tipo[fila['tipo_control']] = (
            conteos_por_tipo.get(fila['tipo_control'], 0) + 1
        )
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos_por_tipo[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1

    return {
        'rangos': rangos,
        'rangos_info': [{'nombre': rango, 'doble': False} for rango in rangos],
        'filas': filas,
    }


def _matriz_rem_a01_seccion_c(tabla):
    """Matriz de la sección C: tipos de control con profesionales anidados y rangos por sexo."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(
        fila.get('rango_etario')
        for fila in filas_origen
        if fila.get('rango_etario') and fila.get('rango_etario') != 'Sin desglose etario'
    ))
    adicionales = {
        (str(fila.get('tipo_control') or '').strip(), str(fila.get('profesional') or '').strip()):
        fila
        for fila in tabla.get('filas_adicionales', [])
    }
    grupos = {}
    for fila in filas_origen:
        tipo = str(fila.get('tipo_control') or '').strip()
        profesional = str(fila.get('profesional') or '').strip()
        if not tipo or tipo.upper() == 'TOTAL' or tipo.replace('.', '', 1).isdigit():
            continue
        clave = (tipo, profesional)
        grupo = grupos.setdefault(clave, {
            'tipo_control': tipo,
            'profesional': profesional or '0',
            'total': fila.get('total') or '0',
            'hombres': '0',
            'mujeres': '0',
            'rangos': {},
        })
        grupo['total'] = fila.get('total') or grupo['total']
        fila_adicional = adicionales.get(clave)
        if fila_adicional:
            grupo['hombres'] = fila_adicional.get('masculino_total') or '0'
            grupo['mujeres'] = fila_adicional.get('femenino_total') or '0'
            grupo['adicionales'] = {
                'pueblos_originarios': fila_adicional.get('pueblos_originarios') or '0',
                'migrantes': fila_adicional.get('migrantes') or '0',
                'extension_horaria_praps': fila_adicional.get('extension_horaria_praps') or '0',
            }
        grupo['rangos'][fila.get('rango_etario')] = (
            fila.get('masculino_rango') or '0',
            fila.get('femenino_rango') or '0',
        )

    filas = []
    for grupo in grupos.values():
        filas.append({
            'tipo_control': grupo['tipo_control'],
            'profesional': grupo['profesional'],
            'total': grupo['total'],
            'hombres': grupo['hombres'],
            'mujeres': grupo['mujeres'],
            'valores_rangos': [
                grupo['rangos'].get(rango, ('0', '0'))
                for rango in rangos
            ],
            'adicionales': grupo.get('adicionales', {
                'pueblos_originarios': '0',
                'migrantes': '0',
                'extension_horaria_praps': '0',
            }),
        })

    conteos_por_tipo = {}
    for fila in filas:
        conteos_por_tipo[fila['tipo_control']] = (
            conteos_por_tipo.get(fila['tipo_control'], 0) + 1
        )
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos_por_tipo[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1

    return {
        'rangos': rangos,
        'rangos_info': [{'nombre': rango, 'doble': True} for rango in rangos],
        'filas': filas,
    }


def _matriz_rem_a01_seccion_d(tabla):
    """Matriz de la sección D: lugar del control y rangos 10-14/15-19 por sexo."""
    rangos = ['10 - 14 años', '15 - 19 años']
    filas = []

    for lugar in tabla.get('lugares_control', []):
        rangos_lugar = {}
        for rango_fila in lugar.get('filas', []):
            rango = rango_fila.get('rango_etario')
            rangos_lugar[rango] = {
                'ambos': rango_fila.get('total_rango') or '0',
                'masculino': rango_fila.get('masculino_rango') or '0',
                'femenino': rango_fila.get('femenino_rango') or '0',
            }
        filas.append({
            'lugar': lugar.get('nombre') or '0',
            'es_total': False,
            'rangos': {
                rango: rangos_lugar.get(rango, {
                    'ambos': '0',
                    'masculino': '0',
                    'femenino': '0',
                })
                for rango in rangos
            },
            'valores_rangos': [
                (
                    rangos_lugar.get(rango, {}).get('ambos', '0'),
                    rangos_lugar.get(rango, {}).get('masculino', '0'),
                    rangos_lugar.get(rango, {}).get('femenino', '0'),
                )
                for rango in rangos
            ],
            'adicionales': lugar.get('adicionales', {}),
        })

    total = tabla.get('total_control')
    if total:
        filas.append({
            'lugar': 'TOTAL',
            'es_total': True,
            'rangos': {
                rango: total.get('rangos', {}).get(rango, {
                    'ambos': '0',
                    'masculino': '0',
                    'femenino': '0',
                })
                for rango in rangos
            },
            'valores_rangos': [
                (
                    total.get('rangos', {}).get(rango, {}).get('ambos', '0'),
                    total.get('rangos', {}).get(rango, {}).get('masculino', '0'),
                    total.get('rangos', {}).get(rango, {}).get('femenino', '0'),
                )
                for rango in rangos
            ],
            'adicionales': total.get('adicionales', {}),
        })

    columnas_adicionales = list(tabla.get('columnas_adicionales', []))
    return {
        'rangos': rangos,
        'rangos_info': [{'nombre': rango, 'ambos': True} for rango in rangos],
        'filas': filas,
        'columnas_adicionales': columnas_adicionales,
    }


def _matriz_rem_a01_seccion_f(tabla):
    """Matriz de la sección F: riesgo G1-G3 con rangos y sexo desglosado."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(
        fila.get('rango_etario')
        for fila in filas_origen
        if fila.get('rango_etario') and fila.get('rango_etario') != 'Sin desglose etario'
    ))
    adicionales = {
        str(fila.get('tipo_control') or '').strip(): fila
        for fila in tabla.get('filas_adicionales', [])
    }
    grupos = {}
    for fila in filas_origen:
        tipo = str(fila.get('tipo_control') or '').strip()
        if not tipo or tipo.upper() == 'TOTAL':
            continue
        grupo = grupos.setdefault(tipo, {
            'tipo_control': tipo,
            'total': fila.get('total') or '0',
            'hombres': fila.get('masculino_total') or '0',
            'mujeres': fila.get('femenino_total') or '0',
            'rangos': {},
        })
        grupo['total'] = fila.get('total') or grupo['total']
        grupo['hombres'] = fila.get('masculino_total') or grupo['hombres']
        grupo['mujeres'] = fila.get('femenino_total') or grupo['mujeres']
        grupo['rangos'][fila.get('rango_etario')] = (
            fila.get('masculino_rango') or '0',
            fila.get('femenino_rango') or '0',
        )

    filas = []
    for tipo, grupo in grupos.items():
        fila_adicional = adicionales.get(tipo, {})
        filas.append({
            'tipo_control': tipo,
            'total': grupo['total'],
            'hombres': grupo['hombres'],
            'mujeres': grupo['mujeres'],
            'valores_rangos': [
                grupo['rangos'].get(rango, ('0', '0'))
                for rango in rangos
            ],
            'pueblos_originarios': fila_adicional.get('pueblos_originarios') or '0',
            'migrantes': fila_adicional.get('migrantes') or '0',
        })

    return {
        'rangos': rangos,
        'rangos_info': [{'nombre': rango, 'doble': True} for rango in rangos],
        'filas': filas,
    }


def _matriz_rem_a06(tabla, titulo_seccion=''):
    """Agrupa A06 por actividad/profesional y despliega rangos en columnas, como REM-A03."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(fila.get('rango_etario') for fila in filas_origen))
    columnas_adicionales = tabla.get('columnas_adicionales', [])
    adicionales_por_grupo = {}
    for fila in tabla.get('filas_adicionales', []):
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        adicionales_por_grupo.setdefault(clave, fila.get('valores_columnas', []))
    grupos = {}
    for fila in filas_origen:
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        if clave not in grupos:
            grupos[clave] = {
                'actividad': clave[0],
                'profesional': clave[1],
                'ambos': fila.get('total') or '0',
                'hombres_total': fila.get('masculino_total'),
                'mujeres_total': fila.get('femenino_total'),
                'rangos': {},
                'valores_adicionales': adicionales_por_grupo.get(
                    clave, ['0'] * len(columnas_adicionales)
                ),
            }
        if fila.get('tiene_desglose_sexo_etario'):
            valores = (
                fila.get('masculino_rango') if fila.get('masculino_rango') is not None else '0',
                fila.get('femenino_rango') if fila.get('femenino_rango') is not None else '0',
            )
        elif fila.get('sin_sexo') or fila.get('rango_simple'):
            valores = (fila.get('total_rango') or '0',)
        else:
            valores = ('0', '0')
        grupos[clave]['rangos'][fila.get('rango_etario')] = valores

    filas = []
    for grupo in grupos.values():
        actividad_normalizada = unicodedata.normalize(
            'NFKD', str(grupo['actividad'])
        ).upper().strip()
        profesional_normalizado = unicodedata.normalize(
            'NFKD', str(grupo['profesional'])
        ).upper().strip()
        if actividad_normalizada == 'TOTAL' or profesional_normalizado == 'TOTAL':
            continue
        valores_rangos = [
            grupo['rangos'].get(rango, ('0',) if rango in {
                fila.get('rango_etario') for fila in filas_origen
                if fila.get('sin_sexo') or fila.get('rango_simple')
            } else ('0', '0'))
            for rango in rangos
        ]
        actividad = grupo['actividad']
        if actividad == 'Controles Salud Mental':
            condicion = 'Controles Salud Mental'
        elif actividad.startswith('Psicoterapia'):
            condicion = 'Psicoterapia'
        else:
            condicion = actividad
        filas.append({
            'actividad': grupo['actividad'],
            'condicion': condicion,
            'profesional': grupo['profesional'] or '0',
            'ambos': grupo['ambos'],
            'hombres': grupo['hombres_total'] if grupo['hombres_total'] is not None else _sumar_valores([
                par[0] for par in valores_rangos if len(par) == 2
            ]),
            'mujeres': grupo['mujeres_total'] if grupo['mujeres_total'] is not None else _sumar_valores([
                par[1] for par in valores_rangos if len(par) == 2
            ]),
            'valores_rangos': valores_rangos,
            'valores_adicionales': grupo['valores_adicionales'],
        })

    rangos_simples = {
        fila.get('rango_etario') for fila in filas_origen
        if fila.get('sin_sexo') or fila.get('rango_simple')
    }
    conteos_condicion = {}
    for fila in filas:
        condicion = fila['condicion']
        conteos_condicion[condicion] = conteos_condicion.get(condicion, 0) + 1
    condicion_anterior = None
    for fila in filas:
        if fila['condicion'] != condicion_anterior:
            fila['mostrar_condicion'] = True
            fila['condicion_rowspan'] = conteos_condicion[fila['condicion']]
            condicion_anterior = fila['condicion']
        else:
            fila['mostrar_condicion'] = False
            fila['condicion_rowspan'] = 1
    titulo_normalizado = unicodedata.normalize('NFKD', str(titulo_seccion)).upper()
    sin_subcondicion = (
        'SECCIÓN F' in titulo_normalizado
        or 'SECCIÓN G' in titulo_normalizado
        or 'SECCION L' in titulo_normalizado
    )
    profesional_primario = 'SECCIÓN H' in titulo_normalizado or 'SECCIÓN K' in titulo_normalizado
    return {
        'rangos_info': [
            {'nombre': rango, 'doble': rango not in rangos_simples}
            for rango in rangos
        ],
        'filas': filas,
        'columnas_adicionales': [
            columna.get('label', '') if isinstance(columna, dict) else str(columna)
            for columna in columnas_adicionales
        ],
        'total_en_tabla': True,
        'sin_total': False,
        'sin_sexo': bool(rangos) and all(rango in rangos_simples for rango in rangos),
        'sin_subcondicion': sin_subcondicion,
        'profesional_primario': profesional_primario,
    }


def _completar_totales_sexo_a06(tabla):
    """Recupera los totales por sexo de los rangos antes de aplicar filtros de edad."""
    grupos = {}
    for fila in tabla.get('filas', []):
        clave = (fila.get('tipo_control'), fila.get('profesional'))
        grupos.setdefault(clave, []).append(fila)
    for filas in grupos.values():
        hombres = _sumar_valores([
            fila.get('masculino_rango') for fila in filas
        ])
        mujeres = _sumar_valores([
            fila.get('femenino_rango') for fila in filas
        ])
        for fila in filas:
            if hombres != '0':
                fila['masculino_total'] = hombres
            if mujeres != '0':
                fila['femenino_total'] = mujeres


def _matriz_rem_a07(tabla):
    """Agrupa los rangos de A07 en una fila por especialidad."""
    columnas = tabla.get('columnas_adicionales', [])
    rangos_info = tabla.get('rangos_info', [])
    extras = {}
    for fila in tabla.get('filas_adicionales', []):
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        extras.setdefault(clave, fila.get('valores_columnas', []))

    grupos = {}
    for fila in tabla.get('filas', []):
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        if clave not in grupos:
            grupos[clave] = {
                'actividad': clave[0],
                'total': fila.get('total') or '0',
                'rangos': {},
                'valores_adicionales': extras.get(clave, ['0'] * len(columnas)),
            }
        grupos[clave]['rangos'][fila.get('rango_etario')] = fila.get('total_rango') or '0'

    filas = []
    for grupo in grupos.values():
        valores = grupo['valores_adicionales']
        filas.append({
            'actividad': grupo['actividad'] or '0',
            'total': grupo['total'],
            'valores_rangos': [
                grupo['rangos'].get(rango['nombre'], '0') for rango in rangos_info
            ],
            'hombres': valores[0] if len(valores) > 0 else '0',
            'mujeres': valores[1] if len(valores) > 1 else '0',
            'valores_adicionales': valores[2:],
        })
    return {
        'rangos_info': rangos_info,
        'grupos_adicionales': [
            {'nombre': 'Beneficiarios', 'columnas': ['Hombres', 'Mujeres']},
            {'nombre': 'Consultas nuevas según origen', 'columnas': [
                columna.get('label', '') if isinstance(columna, dict) else str(columna)
                for columna in columnas[2:10]
            ]},
            {'nombre': 'Consultas resueltas por Médico General', 'columnas': [
                columna.get('label', '') if isinstance(columna, dict) else str(columna)
                for columna in columnas[10:12]
            ]},
        ],
        'filas': filas,
    }


def _matriz_etaria_horizontal(tabla, mostrar_totales_sexo=True):
    """Pasa tablas etarias a una matriz horizontal por tipo/profesional."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(fila.get('rango_etario') for fila in filas_origen))
    rangos_simples = {
        fila.get('rango_etario') for fila in filas_origen
        if fila.get('sin_sexo') or fila.get('rango_simple')
        or fila.get('rango_etario') == 'Sin desglose etario'
    }
    columnas_adicionales = tabla.get('columnas_adicionales', [])
    adicionales_por_grupo = {}
    for fila in tabla.get('filas_adicionales', []):
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        adicionales_por_grupo.setdefault(clave, fila.get('valores_columnas', []))
    grupos = {}
    for fila in filas_origen:
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        if clave not in grupos:
            grupos[clave] = {
                'actividad': clave[0],
                'profesional': clave[1],
                'total': fila.get('total') or '0',
                'hombres_total': fila.get('masculino_total'),
                'mujeres_total': fila.get('femenino_total'),
                'rangos': {},
                'valores_adicionales': adicionales_por_grupo.get(
                    clave, ['0'] * len(columnas_adicionales)
                ),
            }
        if fila.get('tiene_desglose_sexo_etario'):
            valores = (
                fila.get('masculino_rango') or '0',
                fila.get('femenino_rango') or '0',
            )
        else:
            valores = (fila.get('total_rango') or '0',)
        grupos[clave]['rangos'][fila.get('rango_etario')] = valores

    filas = []
    for grupo in grupos.values():
        valores_rangos = [
            grupo['rangos'].get(rango, ('0',) if rango in rangos_simples else ('0', '0'))
            for rango in rangos
        ]
        filas.append({
            'actividad': grupo['actividad'] or '0',
            'profesional': grupo['profesional'] or '0',
            'total': grupo['total'],
            'hombres': grupo['hombres_total'] if grupo['hombres_total'] is not None else '0',
            'mujeres': grupo['mujeres_total'] if grupo['mujeres_total'] is not None else '0',
            'valores_rangos': valores_rangos,
            'valores_adicionales': grupo['valores_adicionales'],
        })
    tiene_jerarquia = any(
        fila['actividad'] not in ('', '0')
        and fila['profesional'] not in ('', '0')
        for fila in filas
    )
    if tiene_jerarquia:
        columnas_etiqueta = [
            tabla.get('titulo') or 'Actividad',
            tabla.get('columna_profesional') or 'Profesional',
        ]
        _agregar_etiquetas_jerarquicas(
            filas,
            columnas_etiqueta,
            lambda fila: [
                fila['actividad'] if fila['actividad'] != '0' else '',
                fila['profesional'] if fila['profesional'] != '0' else '',
            ],
        )
    grupos_adicionales = []
    for index, columna in enumerate(columnas_adicionales):
        nombre_grupo = columna.get('grupo') or columna.get('label') or 'Otros datos'
        grupo = next((item for item in grupos_adicionales if item['nombre'] == nombre_grupo), None)
        if grupo is None:
            grupo = {'nombre': nombre_grupo, 'columnas': [], 'indices': []}
            grupos_adicionales.append(grupo)
        grupo['columnas'].append(columna.get('label') or '')
        grupo['indices'].append(index)
    matriz = {
        'rangos_info': [
            {'nombre': rango, 'doble': rango not in rangos_simples}
            for rango in rangos
        ],
        'filas': filas,
        'grupos_adicionales': grupos_adicionales,
        'total_en_tabla': True,
        'mostrar_totales_sexo': mostrar_totales_sexo,
        'sin_sexo': bool(rangos) and all(rango in rangos_simples for rango in rangos),
    }
    if tiene_jerarquia:
        matriz['columnas_etiqueta'] = columnas_etiqueta
    return matriz


def _agregar_etiquetas_jerarquicas(filas, columnas, obtener_etiquetas):
    valores_filas = [obtener_etiquetas(fila) for fila in filas]
    for index, fila in enumerate(filas):
        fila['etiquetas'] = []
        for nivel, nombre in enumerate(columnas):
            valores = valores_filas[index]
            mismo_prefijo_anterior = (
                index > 0
                and valores_filas[index - 1][:nivel + 1] == valores[:nivel + 1]
                and valores[nivel] != ''
            )
            if mismo_prefijo_anterior:
                fila['etiquetas'].append({
                    'mostrar': False,
                    'rowspan': 1,
                    'nombre': valores[nivel],
                })
                continue
            rowspan = 1
            if valores[nivel]:
                for siguiente in range(index + 1, len(filas)):
                    if (
                        valores_filas[siguiente][:nivel + 1]
                        != valores[:nivel + 1]
                    ):
                        break
                    rowspan += 1
            fila['etiquetas'].append({
                'mostrar': True,
                'rowspan': rowspan,
                'nombre': valores[nivel],
            })


def _matriz_tabular_rem(tabla):
    """Conserva los encabezados agrupados de una tabla REM sin rangos etarios."""
    columnas = tabla.get('columnas_adicionales', [])
    filas_adicionales = tabla.get('filas_adicionales', [])
    valores_por_tipo = {
        fila.get('tipo_control', '').strip(): fila.get('valores_columnas', [])
        for fila in filas_adicionales
    }
    grupos = []
    for index, columna in enumerate(columnas):
        nombre = columna.get('grupo') or 'Otros datos'
        grupo = next((item for item in grupos if item['nombre'] == nombre), None)
        if grupo is None:
            grupo = {'nombre': nombre, 'columnas': []}
            grupos.append(grupo)
        grupo['columnas'].append(columna.get('label') or '')
    filas = []
    for index, fila in enumerate(tabla.get('filas', [])):
        adicional = (
            filas_adicionales[index]
            if index < len(filas_adicionales)
            and filas_adicionales[index].get('tipo_control', '').strip()
            == fila.get('tipo_control', '').strip()
            else None
        )
        fila_matriz = {
            'actividad': fila.get('tipo_control', '0'),
            'valores': (
                adicional.get('valores_columnas', []) if adicional else
                valores_por_tipo.get(fila.get('tipo_control', '').strip(), [])
            ),
        }
        if fila.get('categorias_jerarquicas'):
            fila_matriz['categorias_jerarquicas'] = fila['categorias_jerarquicas']
        filas.append(fila_matriz)
    matriz = {'grupos': grupos, 'filas': filas}
    columnas_etiqueta = tabla.get('columnas_etiqueta')
    if columnas_etiqueta:
        _agregar_etiquetas_jerarquicas(
            filas,
            columnas_etiqueta,
            lambda fila: fila.get(
                'categorias_jerarquicas',
                [fila['actividad']] + [''] * (len(columnas_etiqueta) - 1),
            ),
        )
        matriz['columnas_etiqueta'] = columnas_etiqueta
    return matriz


def _matriz_rem_a11(tabla):
    """Conserva los pares Procesados/Reactivos por edad en REM-A11."""
    filas_origen = tabla.get('filas', [])
    rangos = list(dict.fromkeys(fila.get('rango_etario') for fila in filas_origen))
    columnas = tabla.get('columnas_adicionales', [])
    extras = {}
    for fila in tabla.get('filas_adicionales', []):
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        extras.setdefault(clave, fila.get('valores_columnas', []))
    grupos = {}
    for fila in filas_origen:
        clave = (fila.get('tipo_control', '').strip(), fila.get('profesional', '').strip())
        if clave not in grupos:
            grupos[clave] = {
                'actividad': clave[0],
                'totales': (fila.get('procesados_total') or '0', fila.get('reactivos_total') or '0'),
                'rangos': {},
                'valores_adicionales': extras.get(clave, ['0'] * len(columnas)),
            }
        grupos[clave]['rangos'][fila.get('rango_etario')] = (
            fila.get('procesados_rango') or '0', fila.get('reactivos_rango') or '0'
        )
    filas = [{
        'actividad': grupo['actividad'] or '0',
        'totales': grupo['totales'],
        'valores_rangos': [grupo['rangos'].get(rango, ('0', '0')) for rango in rangos],
        'valores_adicionales': grupo['valores_adicionales'],
    } for grupo in grupos.values()]
    grupos_extra = []
    for index, columna in enumerate(columnas):
        nombre = columna.get('grupo') or columna.get('label') or 'Otros datos'
        grupo = next((item for item in grupos_extra if item['nombre'] == nombre), None)
        if grupo is None:
            grupo = {'nombre': nombre, 'columnas': []}
            grupos_extra.append(grupo)
        grupo['columnas'].append(columna.get('label') or '')
    return {
        'rangos_info': [{'nombre': rango} for rango in rangos],
        'grupos_adicionales': grupos_extra,
        'filas': filas,
        'totales': filas[0]['totales'] if filas else ('0', '0'),
    }


@login_required
def rem_analisis_view(request):
    archivos = list(ArchivoREM.objects.order_by('-subido_el', '-id'))
    archivo_id = request.GET.get('archivo')
    if archivo_id:
        if not archivo_id.isdigit():
            raise Http404("El identificador del archivo REM no es válido.")
        archivo = next((item for item in archivos if item.id == int(archivo_id)), None)
        if archivo is None:
            raise Http404("No existe el archivo REM seleccionado.")
    else:
        archivo = None

    hojas = []
    hoja_seleccionada = ''
    detalle = None
    error_lectura = ''
    errores_archivos = []
    rango_seleccionado = request.GET.get('edad', '')
    tipo_control_seleccionado = request.GET.get('tipo_control', '')
    seccion_seleccionada = request.GET.get('seccion', '')
    secciones_disponibles = []
    rangos_disponibles = []
    tipos_control_disponibles = []
    if archivo_id:
        try:
            if not archivo.archivo.storage.exists(archivo.archivo.name):
                raise FileNotFoundError(f"No existe el archivo guardado para {archivo.nombre_original}.")
            hojas = _hojas_permitidas(request, archivo)
        except (OSError, BadZipFile, InvalidFileException) as exc:
            error_lectura = str(exc)
            hojas = []
    else:
        for candidato in archivos:
            if not candidato.archivo.storage.exists(candidato.archivo.name):
                errores_archivos.append(
                    f"No existe el archivo guardado para {candidato.nombre_original}."
                )
                continue
            try:
                hojas_candidato = _hojas_permitidas(request, candidato)
            except (OSError, BadZipFile, InvalidFileException) as exc:
                errores_archivos.append(f"No se pudo leer {candidato.nombre_original}: {exc}")
                continue
            if hojas_candidato:
                archivo = candidato
                hojas = hojas_candidato
                break
            errores_archivos.append(
                f"{candidato.nombre_original} no contiene hojas REM reconocibles."
            )

    if archivo_id and not error_lectura and not hojas:
        errores_archivos.append(
            f"{archivo.nombre_original} no contiene hojas REM reconocibles."
        )

    if archivo and hojas:
        codigos_hojas = {hoja['codigo'] for hoja in hojas}
        hoja_seleccionada = request.GET.get('hoja', '')
        if hoja_seleccionada and hoja_seleccionada not in codigos_hojas:
            raise Http404("La hoja REM seleccionada no existe en este archivo.")
        if not hoja_seleccionada:
            hoja_seleccionada = hojas[0]['codigo']
        codigo_hoja_seleccionada = re.sub(
            r'[^A-Z0-9]', '', str(hoja_seleccionada).upper()
        )

        try:
            detalle = analizar_archivo(archivo, hoja_seleccionada)
        except (OSError, BadZipFile, InvalidFileException) as exc:
            error_lectura = str(exc)
            detalle = None
        else:
            if hoja_seleccionada == 'A02':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        tabla['filas'] = [
                            fila for fila in tabla['filas']
                            if fila['tipo_control'].strip()
                            and not fila['tipo_control'].strip().replace('.', '', 1).isdigit()
                        ]
            universo_a02 = _universo_a02(detalle) if hoja_seleccionada == 'A02' else None
            if universo_a02 is not None:
                for seccion in detalle['secciones']:
                    if not re.match(r'^SECCI[ÓO]N\s+[CD]\s*:', seccion['titulo'].upper()):
                        continue
                    for tabla in seccion['tablas']:
                        categorias = _matriz_a02(tabla, None)['filas']
                        hombres = _sumar_valores([fila['hombres'] for fila in categorias])
                        mujeres = _sumar_valores([fila['mujeres'] for fila in categorias])
                        tabla['universo_a02'] = {
                            'ambos': _sumar_valores([hombres, mujeres]),
                            'hombres': hombres,
                            'mujeres': mujeres,
                        }
            elif re.match(r'^A04(?:$|[^0-9])', str(hoja_seleccionada).upper()):
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if re.match(r'^SECCI[ÓO]N\s+H\b', seccion['titulo'].upper()):
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+I\.[12]\b', seccion['titulo'].upper()):
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+J\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+L\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+M\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+N\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+O\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+P\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+Q\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+R\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+S\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+T\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+U\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        matriz = _matriz_a02(tabla, None)
                        if re.match(r'^SECCI[ÓO]N\s+E\b', seccion['titulo'].upper()):
                            matriz['sin_total'] = False
                            matriz['sin_sexo'] = True
                            matriz['total_en_tabla'] = True
                            matriz['rangos'] = []
                            matriz['rangos_info'] = []
                        tabla['matriz_a02'] = matriz
            elif re.match(r'^A05(?:$|[^0-9])', str(hoja_seleccionada).upper()):
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_seccion_q') or tabla.get('es_seccion_r') or tabla.get('es_seccion_qx') or tabla.get('es_seccion_v') or tabla.get('es_seccion_w') or tabla.get('es_seccion_x'):
                            tabla['matriz_a02'] = None
                            continue
                        if re.match(r'^SECCI[ÓO]N\s+[VWX]\b', seccion['titulo'].upper()):
                            tabla['matriz_a02'] = None
                            continue
                        if tabla.get('es_seccion_a05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_b05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_c05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_c1'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_c2'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_d05') or tabla.get('es_seccion_e05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_f05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_f1'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_g05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_h05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_i05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_j05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_k05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_l05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_m05'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_o05_factores') or tabla.get('es_seccion_o05_diagnosticos'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_n05_factores') or tabla.get('es_seccion_n05_diagnosticos'):
                            tabla['matriz_a02'] = None
                        if tabla.get('es_seccion_p05'):
                            tabla['matriz_a02'] = None
            if hoja_seleccionada == 'A06':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        _completar_totales_sexo_a06(tabla)

            all_ranges = detalle['rangos_etarios']
            seccion_rangos = {}
            control_rangos = {}
            control_secciones = {}
            for seccion in detalle['secciones']:
                rangos_seccion = list(dict.fromkeys(
                    fila['rango_etario']
                    for tabla in seccion['tablas']
                    for fila in tabla['filas']
                    if fila.get('rango_etario') not in (None, 'Sin desglose etario')
                ))
                rangos_filtrados = _rangos_seccion_rem(
                    seccion['titulo'],
                    rangos_seccion,
                    all_ranges,
                )
                seccion_rangos[seccion['titulo']] = rangos_filtrados
                tipos_seccion = list(dict.fromkeys(
                    tipo
                    for tabla in seccion['tablas']
                    for tipo in (
                        [
                            fila['tipo_control']
                            for fila in tabla['filas']
                        ]
                        + [
                            fila['tipo_control']
                            for fila in tabla.get('filas_qx', [])
                        ]
                        + [
                            fila['nombre']
                            for fila in tabla.get('filas_v', [])
                        ]
                        + [
                            fila['tipo_control']
                            for fila in tabla.get('filas_w', [])
                        ]
                        + [
                            fila['tipo_control']
                            for fila in tabla.get('filas_x', [])
                        ]
                        + [
                            fila['actividad']
                            for fila in tabla.get('filas_a06_a3', [])
                        ]
                        + [
                            fila['condicion']
                            for fila in tabla.get('filas_a06_b1', [])
                        ]
                    )
                ))
                secciones_disponibles.append({
                    'titulo': seccion['titulo'],
                    'tipos_control': tipos_seccion,
                    'rangos_etarios': rangos_filtrados,
                })
                for tipo in tipos_seccion:
                    control_key = (seccion['titulo'], tipo)
                    control_rangos[control_key] = rangos_filtrados
                    control_secciones.setdefault(tipo, []).append(seccion['titulo'])

            if seccion_seleccionada and seccion_seleccionada not in seccion_rangos:
                raise Http404("La sección seleccionada no existe en esta hoja REM.")

            if seccion_seleccionada:
                tipos_control_disponibles = next(
                    item['tipos_control']
                    for item in secciones_disponibles
                    if item['titulo'] == seccion_seleccionada
                )
                rangos_disponibles = seccion_rangos[seccion_seleccionada]
                if tipo_control_seleccionado:
                    if tipo_control_seleccionado not in tipos_control_disponibles:
                        raise Http404("El tipo de control seleccionado no existe en esta sección REM.")
                    rangos_disponibles = control_rangos[
                        (seccion_seleccionada, tipo_control_seleccionado)
                    ]
            else:
                tipos_control_disponibles = list(dict.fromkeys(
                    tipo
                    for item in secciones_disponibles
                    for tipo in item['tipos_control']
                ))
                if tipo_control_seleccionado and tipo_control_seleccionado not in tipos_control_disponibles:
                    raise Http404("El tipo de control seleccionado no existe en esta hoja REM.")
                rangos_disponibles = list(dict.fromkeys(
                    rango
                    for item in secciones_disponibles
                    for rango in item['rangos_etarios']
                ))
                if tipo_control_seleccionado:
                    rangos_disponibles = list(dict.fromkeys(
                        rango
                        for titulo in control_secciones[tipo_control_seleccionado]
                        for rango in control_rangos[(titulo, tipo_control_seleccionado)]
                    ))

            if rango_seleccionado and rango_seleccionado not in rangos_disponibles:
                raise Http404("El rango etario seleccionado no existe en la sección o tipo de control.")

            for seccion in detalle['secciones']:
                if seccion_seleccionada and seccion['titulo'] != seccion_seleccionada:
                    continue
                for tabla in seccion['tablas']:
                    if tabla.get('es_seccion_a07_e') or tabla.get('es_seccion_a07_f') or tabla.get('es_seccion_a07_g') or tabla.get('es_seccion_a07_h') or tabla.get('es_seccion_a08_a3') or tabla.get('es_seccion_a08_c') or tabla.get('es_seccion_a08_d') or tabla.get('es_seccion_a08_e') or tabla.get('es_seccion_a08_g1') or tabla.get('es_seccion_a08_h') or tabla.get('es_seccion_a08_i') or tabla.get('es_seccion_a08_j') or tabla.get('es_seccion_a08_k') or tabla.get('es_seccion_a08_l') or tabla.get('es_seccion_a08_m') or tabla.get('es_seccion_a08_n') or tabla.get('es_seccion_a08_p') or tabla.get('es_seccion_a08_r'):
                        continue
                    tabla['filas'] = [
                        fila for fila in tabla['filas']
                        if (not tipo_control_seleccionado or fila['tipo_control'] == tipo_control_seleccionado)
                        and (not rango_seleccionado or fila['rango_etario'] == rango_seleccionado)
                    ]
                    if rango_seleccionado and (
                        tabla.get('es_seccion_g') or tabla.get('es_seccion_h')
                    ):
                        total_field = 'totales_g' if tabla.get('es_seccion_g') else 'totales_h'
                        column_field = 'columnas_g' if tabla.get('es_seccion_g') else 'columnas_h'
                        tabla[total_field] = [
                            format(
                                sum(
                                    (
                                        Decimal(fila['valores'][index])
                                        for fila in tabla['filas']
                                        if fila['valores'][index] not in (None, '0')
                                    ),
                                    Decimal('0'),
                                ).normalize(),
                                'f',
                            )
                            for index in range(len(tabla[column_field]))
                        ]
                    tabla['desglose_demografico'] = [
                        fila for fila in tabla.get('desglose_demografico', [])
                        if not tipo_control_seleccionado or fila['tipo_control'] == tipo_control_seleccionado
                    ]
                    tabla['filas_adicionales'] = [
                        fila for fila in tabla.get('filas_adicionales', [])
                        if not tipo_control_seleccionado or fila['tipo_control'] == tipo_control_seleccionado
                    ]
                    tabla['cursos'] = [
                        curso for curso in tabla.get('cursos', [])
                        if not tipo_control_seleccionado
                        or curso['tipo_control'] == tipo_control_seleccionado
                    ]
                    tabla['lugares_control'] = [
                        {
                            **lugar,
                            'filas': [
                                fila for fila in lugar['filas']
                                if not rango_seleccionado
                                or fila['rango_etario'] == rango_seleccionado
                            ],
                        }
                        for lugar in tabla.get('lugares_control', [])
                        if any(
                            not rango_seleccionado
                            or fila['rango_etario'] == rango_seleccionado
                            for fila in lugar['filas']
                        )
                    ]
                    for lugar in tabla['lugares_control']:
                        for field, key in (
                            ('total_rango', 'total_rango_suma'),
                            ('masculino_rango', 'total_masculino_rango'),
                            ('femenino_rango', 'total_femenino_rango'),
                        ):
                            total_lugar = sum(
                                (
                                    Decimal(fila[field])
                                    for fila in lugar['filas']
                                    if fila.get(field) not in (None, '0')
                                ),
                                Decimal('0'),
                            )
                            lugar[key] = format(total_lugar.normalize(), 'f')
                seccion['tablas'] = [
                    tabla for tabla in seccion['tablas']
                    if tabla['filas']
                    or tabla.get('es_seccion_a03_a5')
                    or tabla.get('es_seccion_q')
                    or tabla.get('es_seccion_r')
                    or tabla.get('es_seccion_qx')
                    or tabla.get('es_seccion_v')
                    or tabla.get('es_seccion_w')
                    or tabla.get('es_seccion_x')
                    or tabla.get('es_seccion_a06_a3')
                    or tabla.get('es_seccion_a06_a1')
                    or tabla.get('es_seccion_a06_b1')
                    or tabla.get('es_seccion_a06_a2')
                    or tabla.get('es_seccion_a06_b3')
                    or tabla.get('es_seccion_a06_b4')
                    or tabla.get('es_seccion_a06_c1')
                    or tabla.get('es_seccion_a06_c2')
                    or tabla.get('es_seccion_a06_c3')
                    or tabla.get('es_seccion_a06_d')
                    or tabla.get('es_seccion_a06_e')
                    or tabla.get('es_seccion_a06_i')
                    or tabla.get('es_seccion_a06_j')
                    or tabla.get('es_seccion_a06_k')
                    or tabla.get('es_seccion_a06_h')
                    or tabla.get('es_seccion_a06_k1')
                    or tabla.get('es_seccion_a06_l')
                    or tabla.get('es_seccion_a07_a1')
                    or tabla.get('es_seccion_a07_b')
                    or tabla.get('es_seccion_a07_c')
                    or tabla.get('es_seccion_a07_d')
                    or tabla.get('es_seccion_a07_e')
                    or tabla.get('es_seccion_a07_f')
                    or tabla.get('es_seccion_a07_g')
                    or tabla.get('es_seccion_a07_h')
                    or tabla.get('es_seccion_a08_a3')
                    or tabla.get('es_seccion_a08_c')
                    or tabla.get('es_seccion_a08_d')
                    or tabla.get('es_seccion_a08_e')
                    or tabla.get('es_seccion_a08_g1')
                    or tabla.get('es_seccion_a08_h')
                    or tabla.get('es_seccion_a11_f')
                    or tabla.get('es_seccion_a09_c')
                    or tabla.get('es_seccion_a09_f')
                    or tabla.get('es_seccion_a09_f1')
                    or tabla.get('es_seccion_a09_g')
                    or tabla.get('es_seccion_a09_h')
                    or tabla.get('es_seccion_a09_i')
                    or tabla.get('es_seccion_a09_f')
                    or tabla.get('es_seccion_a09_f1')
                    or tabla.get('es_seccion_a09_g')
                    or tabla.get('es_seccion_a09_h')
                    or tabla.get('es_seccion_a09_i')
                    or tabla.get('es_seccion_a08_i')
                    or tabla.get('es_seccion_a08_j')
                    or tabla.get('es_seccion_a08_k')
                    or tabla.get('es_seccion_a08_l')
                    or tabla.get('es_seccion_a08_m')
                    or tabla.get('es_seccion_a08_n')
                    or tabla.get('es_seccion_a08_p')
                    or tabla.get('es_seccion_a08_r')
                    or tabla.get('es_seccion_a09_c')
                    or tabla.get('es_seccion_a07_a1')
                    or tabla.get('es_seccion_a07_b')
                    or tabla.get('es_seccion_a07_c')
                    or tabla.get('es_seccion_a07_d')
                    or tabla.get('es_seccion_a06_h')
                    or tabla.get('es_seccion_a06_k1')
                    or tabla.get('es_seccion_a06_l')
                    or tabla.get('es_seccion_a06_k1')
                    or tabla.get('es_seccion_a06_l')
                    or tabla.get('es_seccion_a06_k1')
                    or tabla.get('es_seccion_a06_l')
                    or tabla.get('es_seccion_a06_h')
                    or tabla.get('es_seccion_a06_h')
                    or tabla.get('es_seccion_a06_k')
                    or tabla.get('es_seccion_a06_k')
                    or tabla.get('es_seccion_a06_i')
                    or tabla.get('es_seccion_a06_j')
                    or tabla.get('es_seccion_a06_i')
                    or tabla.get('es_seccion_a06_j')
                    or tabla.get('es_seccion_a06_e')
                    or tabla.get('es_seccion_a06_e')
                    or tabla.get('es_seccion_a06_e')
                    or tabla.get('es_seccion_a06_d')
                    or tabla.get('es_seccion_a06_d')
                    or tabla.get('es_seccion_a06_c1')
                    or tabla.get('es_seccion_a06_c2')
                    or tabla.get('es_seccion_a06_c3')
                    or tabla.get('es_seccion_a06_b4')
                ]
            if hoja_seleccionada == 'A06':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if (
                            tabla.get('es_seccion_a06_a1')
                            or
                            tabla.get('es_seccion_a06_a2')
                            or tabla.get('es_seccion_a06_b1')
                            or tabla.get('es_seccion_a06_a3')
                            or tabla.get('es_seccion_a06_b3')
                            or tabla.get('es_seccion_a06_b4')
                            or tabla.get('es_seccion_a06_c1')
                            or tabla.get('es_seccion_a06_c2')
                            or tabla.get('es_seccion_a06_c3')
                            or tabla.get('es_seccion_a06_d')
                            or tabla.get('es_seccion_a06_e')
                            or tabla.get('es_seccion_a06_h')
                            or tabla.get('es_seccion_a06_i')
                            or tabla.get('es_seccion_a06_j')
                            or tabla.get('es_seccion_a06_k')
                            or tabla.get('es_seccion_a06_k1')
                            or tabla.get('es_seccion_a06_l')
                        ):
                            tabla['matriz_a06'] = None
                        else:
                            tabla['matriz_a06'] = _matriz_rem_a06(tabla, seccion['titulo'])
            if hoja_seleccionada == 'A07':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_seccion_a07_a1') or tabla.get('es_seccion_a07_b') or tabla.get('es_seccion_a07_c') or tabla.get('es_seccion_a07_d') or tabla.get('es_seccion_a07_e') or tabla.get('es_seccion_a07_f') or tabla.get('es_seccion_a07_g') or tabla.get('es_seccion_a07_h'):
                            tabla['matriz_a07'] = None
                        elif tabla.get('es_rem_a07'):
                            tabla['matriz_a07'] = _matriz_rem_a07(tabla)
            if hoja_seleccionada == 'A08':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        tabla['matriz_etaria_horizontal'] = _matriz_etaria_horizontal(tabla)
            if hoja_seleccionada == 'A09':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
                        else:
                            tabla['matriz_etaria_horizontal'] = _matriz_etaria_horizontal(tabla)
            if hoja_seleccionada == 'A11':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        tabla['matriz_a11'] = None if tabla.get('es_seccion_a11_f') else _matriz_rem_a11(tabla)
            if codigo_hoja_seleccionada == 'A11A':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
                        else:
                            tabla['matriz_etaria_horizontal'] = _matriz_etaria_horizontal(
                                tabla, mostrar_totales_sexo=False
                            )
            if codigo_hoja_seleccionada == 'A19A':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        tabla['matriz_etaria_horizontal'] = _matriz_etaria_horizontal(tabla)
            if codigo_hoja_seleccionada == 'A19B':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
            if hoja_seleccionada == 'A21':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
            if hoja_seleccionada == 'A23':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
                        else:
                            tabla['matriz_etaria_horizontal'] = _matriz_etaria_horizontal(tabla)
            if codigo_hoja_seleccionada in {
                'A24', 'A25', 'A26', 'A27', 'A28', 'A29', 'A30', 'A30AR', 'A31',
                'A32', 'A33', 'A34',
            }:
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if tabla.get('es_rem_tabular'):
                            tabla['matriz_tabular'] = _matriz_tabular_rem(tabla)
            if seccion_seleccionada:
                detalle['secciones'] = [
                    seccion for seccion in detalle['secciones']
                    if seccion['titulo'] == seccion_seleccionada
                ]
            else:
                detalle['secciones'] = [
                    seccion for seccion in detalle['secciones']
                    if (hoja_seleccionada == 'A07') or seccion['tablas']
                ]

            for seccion in detalle['secciones']:
                for tabla in seccion['tablas']:
                    grupos_control = []
                    grupos_por_tipo = {}
                    for fila in tabla['filas']:
                        tipo_control = fila['tipo_control']
                        if tipo_control not in grupos_por_tipo:
                            filas_adicionales = [
                                fila_adicional for fila_adicional
                                in tabla.get('filas_adicionales', [])
                                if fila_adicional['tipo_control'] == tipo_control
                            ]
                            grupo = {
                                'tipo_control': tipo_control,
                                'filas': [],
                                'lugares_control': tabla.get('lugares_control', []),
                                'mostrar_tabla_etaria': tabla.get('mostrar_tabla_etaria', True),
                                'mostrar_datos_demograficos': tabla.get('es_seccion_f', False),
                                'sin_profesional': tabla.get('es_seccion_f', False),
                                'columnas_datos_demograficos': (
                                    tabla.get('columnas_adicionales', [])
                                    if tabla.get('es_seccion_f', False) and filas_adicionales
                                    else []
                                ),
                                'filas_datos_demograficos': filas_adicionales,
                                'columnas_adicionales': (
                                    tabla.get('columnas_adicionales', [])
                                    if filas_adicionales and not tabla.get('es_seccion_f', False)
                                    else []
                                ),
                                'filas_adicionales': filas_adicionales,
                                'totales_sexo_por_profesional': {},
                                'total_masculino_rango': Decimal('0'),
                                'total_femenino_rango': Decimal('0'),
                                'total_masculino_control': Decimal('0'),
                                'total_femenino_control': Decimal('0'),
                                'mostrar_columnas_sexo': False,
                                'tiene_desglose_sexo_etario': False,
                            }
                            grupos_por_tipo[tipo_control] = grupo
                            grupos_control.append(grupo)
                        grupo = grupos_por_tipo[tipo_control]
                        grupo['filas'].append(fila)
                        nombre_profesional = fila.get('profesional') or '0'
                        if (
                            nombre_profesional not in grupo['totales_sexo_por_profesional']
                            and (
                                fila.get('masculino_total') is not None
                                or fila.get('femenino_total') is not None
                            )
                        ):
                            grupo['mostrar_columnas_sexo'] = True
                            grupo['totales_sexo_por_profesional'][nombre_profesional] = {
                                'profesional': nombre_profesional,
                                'masculino': fila.get('masculino_total') or '0',
                                'femenino': fila.get('femenino_total') or '0',
                            }
                        if fila.get('tiene_desglose_sexo_etario'):
                            grupo['mostrar_columnas_sexo'] = True
                            grupo['tiene_desglose_sexo_etario'] = True
                            if fila.get('masculino_rango') is not None:
                                grupo['total_masculino_rango'] += Decimal(fila['masculino_rango'])
                            if fila.get('femenino_rango') is not None:
                                grupo['total_femenino_rango'] += Decimal(fila['femenino_rango'])
                        try:
                            valor_rango = Decimal(fila.get('total_rango') or '0')
                        except (InvalidOperation, TypeError):
                            continue
                        grupo['total_rango_suma'] = (
                            grupo.get('total_rango_suma', Decimal('0')) + valor_rango
                        )
                    tabla['grupos_control'] = grupos_control

                for tabla in seccion['tablas']:
                    for grupo in tabla['grupos_control']:
                        total = grupo.get('total_rango_suma')
                        grupo['total_rango_suma'] = (
                            format(total.normalize(), 'f') if total is not None else '0'
                        )
                        grupo['totales_sexo_por_profesional'] = list(
                            grupo['totales_sexo_por_profesional'].values()
                        )
                        grupo['total_masculino_control'] = sum(
                            (
                                Decimal(fila['masculino'])
                                for fila in grupo['totales_sexo_por_profesional']
                            ),
                            Decimal('0'),
                        )
                        grupo['total_femenino_control'] = sum(
                            (
                                Decimal(fila['femenino'])
                                for fila in grupo['totales_sexo_por_profesional']
                            ),
                            Decimal('0'),
                        )
                        grupo['total_masculino_control'] = format(
                            grupo['total_masculino_control'].normalize(),
                            'f',
                        )
                        grupo['total_femenino_control'] = format(
                            grupo['total_femenino_control'].normalize(),
                            'f',
                        )
                        grupo['total_masculino_rango'] = format(
                            grupo['total_masculino_rango'].normalize(),
                            'f',
                        )
                        grupo['total_femenino_rango'] = format(
                            grupo['total_femenino_rango'].normalize(),
                            'f',
                        )
                        if not grupo['columnas_adicionales']:
                            continue

                        profesionales = []
                        profesionales_por_nombre = {}
                        filas_adicionales_por_profesional = {
                            fila['profesional']: fila
                            for fila in grupo['filas_adicionales']
                        }
                        for fila in grupo['filas']:
                            nombre = fila['profesional'] or '0'
                            if nombre not in profesionales_por_nombre:
                                profesional = {
                                    'nombre': nombre,
                                    'filas': [],
                                    'fila_adicional': filas_adicionales_por_profesional.get(nombre),
                                }
                                profesionales_por_nombre[nombre] = profesional
                                profesionales.append(profesional)
                            profesionales_por_nombre[nombre]['filas'].append(fila)
                        grupo['profesionales'] = profesionales

            if universo_a02 is not None:
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        tabla['matriz_a02'] = _matriz_a02(
                            tabla, tabla.get('universo_a02', universo_a02)
                        )
            elif hoja_seleccionada == 'A01':
                for seccion in detalle['secciones']:
                    for tabla in seccion['tablas']:
                        if re.match(
                            r'^SECCI[ÓO]N\s+A\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            tabla['matriz_a01'] = _matriz_rem_a01_seccion_a(tabla)
                        elif re.match(
                            r'^SECCI[ÓO]N\s+B\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            tabla['matriz_a01_b'] = _matriz_rem_a01_seccion_b(tabla)
                        elif re.match(
                            r'^SECCI[ÓO]N\s+C\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            tabla['matriz_a01_c'] = _matriz_rem_a01_seccion_c(tabla)
                        elif re.match(
                            r'^SECCI[ÓO]N\s+D\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            tabla['matriz_a01_d'] = _matriz_rem_a01_seccion_d(tabla)
                        elif re.match(
                            r'^SECCI[ÓO]N\s+E\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            continue
                        elif re.match(
                            r'^SECCI[ÓO]N\s+F\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            tabla['matriz_a01_f'] = _matriz_rem_a01_seccion_f(tabla)
                        elif re.match(
                            r'^SECCI[ÓO]N\s+G\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            continue
                        elif re.match(
                            r'^SECCI[ÓO]N\s+H\b',
                            unicodedata.normalize('NFKC', seccion['titulo']).upper(),
                        ):
                            continue
                        else:
                            tabla['matriz_a02'] = _matriz_a02(
                                tabla, _universo_a01(tabla)
                            )
            elif hoja_seleccionada == 'A03':
                orden_a03 = {
                    codigo: indice
                    for indice, codigo in enumerate(
                        ('A.1', 'A.2', 'A.3', 'A.4', 'A.5', 'A.6'),
                        start=1,
                    )
                }
                detalle['secciones'].sort(
                    key=lambda seccion: next(
                        (
                            indice for codigo, indice in orden_a03.items()
                            if re.search(rf'\b{re.escape(codigo)}\b', seccion['titulo'].upper())
                        ),
                        100,
                    )
                )
                for seccion in detalle['secciones']:
                    titulo_normalizado = unicodedata.normalize(
                        'NFKC',
                        seccion['titulo'],
                    ).upper()
                    codigo_match = re.search(
                        r'\b([A-Z](?:\.\d+)*)\s*:',
                        titulo_normalizado,
                    )
                    a05_match = re.search(
                        r'\b(A\.[1-6])\b',
                        titulo_normalizado,
                    )
                    codigo = (
                        codigo_match.group(1)
                        if codigo_match
                        else a05_match.group(1) if a05_match else None
                    )
                    if not codigo or codigo not in SECCIONES_A03:
                        continue
                    for tabla in seccion['tablas']:
                        if tabla.get('es_seccion_a03_a5'):
                            tabla['matriz_a03_a5'] = {
                                'filas': tabla.get('filas_a03_a5', []),
                                'columnas': tabla.get('columnas_a03_a5', []),
                            }
                            tabla['matriz_a02'] = None
                            continue
                        matriz = _matriz_a02(tabla, None)
                        matriz['sin_total'] = any(f.get('sin_total') for f in tabla['filas'])
                        matriz['universo'] = None
                        matriz['total_en_tabla'] = True
                        tabla['matriz_a02'] = matriz

    hoja_display = next(
        (hoja['titulo'] for hoja in hojas if hoja['codigo'] == hoja_seleccionada),
        hoja_seleccionada,
    )
    return render(request, 'reportes/rem_analisis.html', {
        'archivos': archivos,
        'archivo_seleccionado': archivo,
        'hojas': hojas,
        'hoja_seleccionada': hoja_seleccionada,
        'hoja_display': hoja_display,
        'detalle': detalle,
        'rango_seleccionado': rango_seleccionado,
        'tipo_control_seleccionado': tipo_control_seleccionado,
        'seccion_seleccionada': seccion_seleccionada,
        'secciones_disponibles': secciones_disponibles,
        'rangos_disponibles': rangos_disponibles,
        'tipos_control_disponibles': tipos_control_disponibles,
        'error_lectura': error_lectura,
        'errores_archivos': errores_archivos,
    })


@login_required
def rem_progresion_view(request):
    archivos = list(ArchivoREM.objects.order_by('-ano', '-mes', '-subido_el', '-id'))
    anos_disponibles = sorted({item.ano for item in archivos}, reverse=True)
    archivo_id = request.GET.get('archivo') or request.POST.get('archivo', '')
    archivo = None
    if archivo_id:
        if not archivo_id.isdigit():
            raise Http404("El identificador del archivo REM no es válido.")
        archivo = next((item for item in archivos if item.id == int(archivo_id)), None)
        if archivo is None:
            raise Http404("No existe el archivo REM seleccionado.")
    elif archivos:
        archivo = archivos[0]

    hojas = []
    secciones_disponibles = []
    tipos_control_disponibles = []
    controles_visibles = []
    progresiones = []
    errores_lectura = []
    hoja_seleccionada = request.GET.get('hoja') or request.POST.get('hoja', '')
    seccion_seleccionada = request.GET.get('seccion') or request.POST.get('seccion', '')
    tipo_control_seleccionado = request.GET.get('tipo_control') or request.POST.get('tipo_control', '')
    raw_ano_anual = request.GET.get('ano_anual') or request.POST.get('ano_anual', '')
    ano_anual = (
        int(raw_ano_anual)
        if raw_ano_anual.isdigit() and int(raw_ano_anual) in anos_disponibles
        else archivo.ano if archivo else None
    )
    hoja_display = ''
    error_meta = ''

    if archivo:
        if not archivo.archivo.storage.exists(archivo.archivo.name):
            errores_lectura.append(
                f"No existe el archivo guardado para {archivo.nombre_original}."
            )
        else:
            try:
                hojas = _hojas_permitidas(request, archivo)
            except (OSError, BadZipFile, InvalidFileException) as exc:
                errores_lectura.append(f"No se pudo leer {archivo.nombre_original}: {exc}")

    codigos_hojas = {hoja['codigo'] for hoja in hojas}
    if hoja_seleccionada and hoja_seleccionada not in codigos_hojas:
        raise Http404("La hoja REM seleccionada no existe en el archivo.")
    if not hoja_seleccionada and hojas:
        hoja_seleccionada = hojas[0]['codigo']
    hoja_display = next(
        (hoja['titulo'] for hoja in hojas if hoja['codigo'] == hoja_seleccionada),
        hoja_seleccionada,
    )

    detalle_seleccionado = None
    if archivo and hoja_seleccionada and not errores_lectura:
        try:
            detalle_seleccionado = _analizar_sin_totales(archivo, hoja_seleccionada)
        except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
            errores_lectura.append(f"No se pudo analizar {archivo.nombre_original}: {exc}")
    if detalle_seleccionado:
        secciones_disponibles = [
            {
                'titulo': seccion['titulo'],
                'tipos_control': list(dict.fromkeys(
                    fila['tipo_control']
                    for tabla in seccion['tablas']
                    for fila in tabla['filas']
                )),
            }
            for seccion in detalle_seleccionado['secciones']
        ]
        secciones_disponibles = [
            seccion for seccion in secciones_disponibles if seccion['tipos_control']
        ]
        if seccion_seleccionada and seccion_seleccionada not in {
            seccion['titulo'] for seccion in secciones_disponibles
        }:
            raise Http404("La sección seleccionada no existe en esta hoja REM.")

        seccion_actual = next(
            (
                seccion for seccion in secciones_disponibles
                if seccion['titulo'] == seccion_seleccionada
            ),
            None,
        )
        tipos_control_disponibles = (
            seccion_actual['tipos_control']
            if seccion_actual
            else list(dict.fromkeys(
                tipo
                for seccion in secciones_disponibles
                for tipo in seccion['tipos_control']
            ))
        )
        if tipo_control_seleccionado and tipo_control_seleccionado not in tipos_control_disponibles:
            raise Http404("El tipo de control seleccionado no existe en la hoja o sección REM.")

        controles_visibles = [
            (seccion['titulo'], tipo_control)
            for seccion in secciones_disponibles
            if not seccion_seleccionada or seccion['titulo'] == seccion_seleccionada
            for tipo_control in seccion['tipos_control']
            if not tipo_control_seleccionado or tipo_control == tipo_control_seleccionado
        ]

    if request.method == 'POST':
        accion_general = 'guardar_general' in request.POST
        accion_individual = request.POST.get('guardar_individual', '')
        metas_a_guardar = []

        try:
            if accion_general:
                for indice, (seccion_meta, tipo_meta) in enumerate(controles_visibles):
                    for tipo_meta_objetivo, nombre_campo in (
                        ('mensual', f'valor_meta_mensual_{indice}'),
                        ('anual', f'valor_meta_anual_{indice}'),
                    ):
                        raw_meta = request.POST.get(nombre_campo, '').strip()
                        if raw_meta:
                            metas_a_guardar.append((
                                seccion_meta, tipo_meta, tipo_meta_objetivo, raw_meta,
                            ))
            elif accion_individual:
                coincidencia = re.fullmatch(r'(mensual|anual)_(\d+)', accion_individual)
                if not coincidencia:
                    raise InvalidOperation
                tipo_meta_objetivo, indice = coincidencia.group(1), int(coincidencia.group(2))
                if indice >= len(controles_visibles):
                    raise InvalidOperation
                seccion_meta, tipo_meta = controles_visibles[indice]
                nombre_campo = (
                    f'valor_meta_mensual_{indice}'
                    if tipo_meta_objetivo == 'mensual'
                    else f'valor_meta_anual_{indice}'
                )
                metas_a_guardar.append((
                    seccion_meta,
                    tipo_meta,
                    tipo_meta_objetivo,
                    request.POST.get(nombre_campo, '').strip(),
                ))
            else:
                seccion_meta = request.POST.get('meta_seccion', '')
                tipo_meta = request.POST.get('meta_tipo_control', '')
                tipo_meta_objetivo = request.POST.get('tipo_meta', 'mensual')
                metas_a_guardar.append((
                    seccion_meta,
                    tipo_meta,
                    tipo_meta_objetivo,
                    request.POST.get(
                        'valor_meta_anual' if tipo_meta_objetivo == 'anual' else 'valor_meta',
                        '',
                    ).strip(),
                ))

            if not metas_a_guardar:
                raise InvalidOperation

            metas_validadas = []
            for seccion_meta, tipo_meta, tipo_meta_objetivo, raw_meta in metas_a_guardar:
                seccion_valida = next(
                    (
                        item for item in secciones_disponibles
                        if item['titulo'] == seccion_meta
                        and tipo_meta in item['tipos_control']
                    ),
                    None,
                )
                if (
                    not seccion_valida
                    or not re.fullmatch(r'\d{1,10}', raw_meta)
                    or tipo_meta_objetivo not in {'mensual', 'anual'}
                    or (tipo_meta_objetivo == 'anual' and ano_anual is None)
                ):
                    raise InvalidOperation
                valor_meta = Decimal(int(raw_meta))
                if valor_meta <= 0:
                    raise InvalidOperation
                modelo_meta = (
                    MetaProgresionREM
                    if tipo_meta_objetivo == 'anual'
                    else MetaMensualProgresionREM
                )
                criterios_meta = {
                    'ano': ano_anual if tipo_meta_objetivo == 'anual' else archivo.ano,
                    'hoja': hoja_seleccionada,
                    'seccion': seccion_meta,
                    'tipo_control': tipo_meta,
                }
                if tipo_meta_objetivo == 'mensual':
                    criterios_meta['mes'] = archivo.mes
                metas_validadas.append((modelo_meta, criterios_meta, valor_meta))

            with transaction.atomic():
                for modelo_meta, criterios_meta, valor_meta in metas_validadas:
                    modelo_meta.objects.update_or_create(
                        **criterios_meta,
                        defaults={'valor_meta': valor_meta},
                    )

            query = request.POST.copy()
            for field in (
                'csrfmiddlewaretoken',
                'valor_meta',
                'valor_meta_anual',
                'meta_seccion',
                'meta_tipo_control',
                'tipo_meta',
                'guardar_general',
                'guardar_individual',
            ):
                query.pop(field, None)
            for field in list(query):
                if field.startswith('valor_meta_mensual_') or field.startswith('valor_meta_anual_'):
                    query.pop(field, None)
            return HttpResponseRedirect(
                f"{reverse('rem_progresion')}?{query.urlencode()}"
            )
        except (InvalidOperation, ValueError):
            error_meta = "Ingresa metas como números enteros mayores que cero. En el guardado general, completa al menos una meta."

    metas_mes = {}
    metas_ano = {}
    if archivo and hoja_seleccionada:
        metas_mes = {
            (meta.seccion, meta.tipo_control): meta
            for meta in MetaMensualProgresionREM.objects.filter(
                ano=archivo.ano,
                mes=archivo.mes,
                hoja=hoja_seleccionada,
            )
        }
    if ano_anual is not None and hoja_seleccionada:
        metas_ano = {
            (meta.seccion, meta.tipo_control): meta
            for meta in MetaProgresionREM.objects.filter(
                ano=ano_anual,
                hoja=hoja_seleccionada,
            )
        }

    totales_ano = {}
    if detalle_seleccionado and ano_anual is not None:
        controles = controles_visibles
        totales_ano = {control: Decimal('0') for control in controles}
        archivos_ano_por_mes = {}
        for archivo_ano in archivos:
            if archivo_ano.ano == ano_anual:
                archivos_ano_por_mes.setdefault(archivo_ano.mes, archivo_ano)

        for archivo_ano in archivos_ano_por_mes.values():
            if not archivo_ano.archivo.storage.exists(archivo_ano.archivo.name):
                errores_lectura.append(
                    f"No existe el archivo guardado para {archivo_ano.nombre_original} "
                    f"({archivo_ano.get_mes_display()} {ano_anual})."
                )
                continue
            try:
                if archivo_ano.id == archivo.id:
                    detalle_ano = detalle_seleccionado
                else:
                    hojas_ano = _hojas_permitidas(request, archivo_ano)
                    if hoja_seleccionada not in {hoja['codigo'] for hoja in hojas_ano}:
                        continue
                    detalle_ano = _analizar_sin_totales(archivo_ano, hoja_seleccionada)
                for seccion, tipo_control in controles:
                    totales_ano[(seccion, tipo_control)] += _total_seccion_control_rem(
                        detalle_ano,
                        seccion,
                        tipo_control,
                    )
            except (
                OSError, BadZipFile, InvalidFileException, ValueError,
                KeyError, InvalidOperation,
            ) as exc:
                errores_lectura.append(
                    f"No se pudo incluir {archivo_ano.nombre_original} "
                    f"({archivo_ano.get_mes_display()} {ano_anual}) en el cálculo anual: {exc}"
                )

    if detalle_seleccionado:
        for seccion in secciones_disponibles:
            if seccion_seleccionada and seccion['titulo'] != seccion_seleccionada:
                continue
            for tipo_control in seccion['tipos_control']:
                if tipo_control_seleccionado and tipo_control != tipo_control_seleccionado:
                    continue
                meta = metas_mes.get((seccion['titulo'], tipo_control))
                meta_anual = metas_ano.get((seccion['titulo'], tipo_control))
                total_mes = _total_seccion_control_rem(
                    detalle_seleccionado,
                    seccion['titulo'],
                    tipo_control,
                )
                progresiones.append({
                    'indice': len(progresiones),
                    'seccion': seccion['titulo'],
                    'tipo_control': tipo_control,
                    'total': total_mes,
                    'meta': meta.valor_meta if meta else None,
                    'porcentaje': (
                        float(total_mes / meta.valor_meta * 100) if meta else None
                    ),
                    'ancho_avance': (
                        min(float(total_mes / meta.valor_meta * 100), 100)
                        if meta else 0
                    ),
                    'total_anual': totales_ano.get(
                        (seccion['titulo'], tipo_control),
                        Decimal('0'),
                    ),
                    'meta_anual': meta_anual.valor_meta if meta_anual else None,
                    'porcentaje_anual': (
                        float(
                            totales_ano.get(
                                (seccion['titulo'], tipo_control),
                                Decimal('0'),
                            ) / meta_anual.valor_meta * 100
                        )
                        if meta_anual else None
                    ),
                    'ancho_avance_anual': (
                        min(
                            float(
                                totales_ano.get(
                                    (seccion['titulo'], tipo_control),
                                    Decimal('0'),
                                ) / meta_anual.valor_meta * 100
                            ),
                            100,
                        )
                        if meta_anual else 0
                    ),
                    'chart_id': f"chart-{len(progresiones)}",
                    'form_id': f"form-{len(progresiones)}",
                    'form_anual_id': f"form-anual-{len(progresiones)}",
                })

    return render(request, 'reportes/rem_progresion.html', {
        'archivos': archivos,
        'archivo_seleccionado': archivo,
        'hojas': hojas,
        'hoja_seleccionada': hoja_seleccionada,
        'hoja_display': hoja_display,
        'secciones_disponibles': secciones_disponibles,
        'seccion_seleccionada': seccion_seleccionada,
        'tipos_control_disponibles': tipos_control_disponibles,
        'tipo_control_seleccionado': tipo_control_seleccionado,
        'anos_disponibles': anos_disponibles,
        'ano_anual': ano_anual,
        'progresiones': progresiones,
        'mes_display': archivo.get_mes_display() if archivo else '',
        'errores_lectura': errores_lectura,
        'error_meta': error_meta,
    })


def _total_seccion_control_rem(detalle, titulo_seccion, tipo_control):
    seccion = next(
        (item for item in detalle['secciones'] if item['titulo'] == titulo_seccion),
        None,
    )
    if not seccion:
        return Decimal('0')

    total = Decimal('0')
    for tabla in seccion['tablas']:
        filas_control = [
            fila for fila in tabla['filas']
            if fila['tipo_control'] == tipo_control
        ]
        filas_con_total_etario = [
            fila for fila in filas_control
            if fila.get('total_rango') not in (None, '', '0')
        ]
        if filas_con_total_etario:
            total += sum(
                (Decimal(fila['total_rango']) for fila in filas_con_total_etario),
                Decimal('0'),
            )
        else:
            total += sum(
                (Decimal(fila['total']) for fila in filas_control if fila.get('total') not in (None, '', '0')),
                Decimal('0'),
            )
    return total


@login_required
def reporte_comparativo_view(request):
    """
    Reporte comparativo histórico respecto a años anteriores (RF-07).
    """
    # Último archivo cargado por (año, mes)
    archivos_por_periodo = {}
    for item in ArchivoREM.objects.order_by('subido_el', 'id'):
        archivos_por_periodo[(item.ano, item.mes)] = item
    anos_disponibles = sorted({ano for ano, _ in archivos_por_periodo}, reverse=True)

    raw_ano = request.GET.get('ano', '')
    ano_seleccionado = int(raw_ano) if raw_ano.isdigit() else None
    if ano_seleccionado is not None and ano_seleccionado not in anos_disponibles:
        ano_seleccionado = None
    anos_mostrar = [ano_seleccionado] if ano_seleccionado else anos_disponibles

    hoja_seleccionada = request.GET.get('hoja', '')
    seccion_seleccionada = request.GET.get('seccion', '')
    tipo_control_seleccionado = request.GET.get('tipo_control', '')

    errores_lectura = []
    detalles = {}

    def _detalle(archivo_item, hoja):
        clave = (archivo_item.id, hoja)
        if clave not in detalles:
            try:
                detalles[clave] = _analizar_sin_totales(archivo_item, hoja)
            except (OSError, BadZipFile, InvalidFileException, ValueError, KeyError):
                detalles[clave] = None
        return detalles[clave]

    # Hojas: las del archivo más reciente
    hojas = []
    referencia = None
    if archivos_por_periodo:
        referencia = max(archivos_por_periodo.values(), key=lambda a: (a.ano, a.mes))
        try:
            hojas = _hojas_permitidas(request, referencia)
        except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
            errores_lectura.append(f"No se pudo leer {referencia.nombre_original}: {exc}")

    codigos_hojas = {h['codigo'] for h in hojas}
    if hoja_seleccionada not in codigos_hojas:
        hoja_seleccionada = hojas[0]['codigo'] if hojas else ''
    hoja_display = next(
        (h['titulo'] for h in hojas if h['codigo'] == hoja_seleccionada), hoja_seleccionada
    )

    secciones = []
    if referencia and hoja_seleccionada:
        detalle_ref = _detalle(referencia, hoja_seleccionada)
        if detalle_ref:
            for seccion in detalle_ref['secciones']:
                tipos = list(dict.fromkeys(
                    fila['tipo_control']
                    for tabla in seccion['tablas']
                    for fila in tabla['filas']
                ))
                if tipos:
                    secciones.append({'titulo': seccion['titulo'], 'tipos_control': tipos})

    titulos_secciones = {s['titulo'] for s in secciones}
    if seccion_seleccionada not in titulos_secciones:
        seccion_seleccionada = secciones[0]['titulo'] if secciones else ''
    seccion_actual = next((s for s in secciones if s['titulo'] == seccion_seleccionada), None)
    tipos_control_disponibles = seccion_actual['tipos_control'] if seccion_actual else []
    if tipo_control_seleccionado not in tipos_control_disponibles:
        tipo_control_seleccionado = tipos_control_disponibles[0] if tipos_control_disponibles else ''

    comparativa_datos = []
    if hoja_seleccionada and seccion_seleccionada and tipo_control_seleccionado:
        metas = {
            (m.ano, m.mes): m.valor_meta
            for m in MetaMensualProgresionREM.objects.filter(
                hoja=hoja_seleccionada,
                seccion=seccion_seleccionada,
                tipo_control=tipo_control_seleccionado,
            )
        }
        for ano in sorted(anos_mostrar):
            totales = [None] * 12
            porcentajes = [None] * 12
            for mes in range(1, 13):
                archivo_mes = archivos_por_periodo.get((ano, mes))
                if not archivo_mes:
                    continue
                detalle = _detalle(archivo_mes, hoja_seleccionada)
                if not detalle:
                    continue
                total = _total_seccion_control_rem(
                    detalle, seccion_seleccionada, tipo_control_seleccionado
                )
                totales[mes - 1] = float(total)
                meta = metas.get((ano, mes))
                if meta:
                    porcentajes[mes - 1] = round(float(total / meta * 100), 1)
            con_total = [v for v in totales if v is not None]
            con_pct = [v for v in porcentajes if v is not None]
            comparativa_datos.append({
                'ano': ano,
                'totales': totales,
                'porcentajes': porcentajes,
                'suma': sum(con_total) if con_total else None,
                'promedio_pct': round(sum(con_pct) / len(con_pct), 1) if con_pct else None,
            })

    return render(request, 'reportes/comparativo.html', {
        'anos_disponibles': anos_disponibles,
        'ano_seleccionado': ano_seleccionado,
        'hojas': hojas,
        'hoja_seleccionada': hoja_seleccionada,
        'hoja_display': hoja_display,
        'secciones': secciones,
        'seccion_seleccionada': seccion_seleccionada,
        'tipos_control_disponibles': tipos_control_disponibles,
        'tipo_control_seleccionado': tipo_control_seleccionado,
        'comparativa_datos': comparativa_datos,
        'datos_grafico': [
            {'ano': c['ano'], 'totales': c['totales']} for c in comparativa_datos
        ],
        'errores_lectura': errores_lectura,
    })


def _datos_avance_exportacion(request):
    anos_disponibles = list(
        ArchivoREM.objects.values_list('ano', flat=True).distinct().order_by('-ano')
    )
    raw_ano = request.GET.get('ano', '')
    ano = int(raw_ano) if raw_ano.isdigit() else (
        anos_disponibles[0] if anos_disponibles else timezone.now().year
    )
    raw_mes = request.GET.get('mes', '')
    mes = int(raw_mes) if raw_mes.isdigit() and 1 <= int(raw_mes) <= 12 else 3
    archivo = ArchivoREM.objects.filter(ano=ano, mes=mes).order_by(
        '-subido_el', '-id'
    ).first()
    hoja = request.GET.get('hoja', '')
    seccion = request.GET.get('seccion', '')
    if not archivo:
        return ano, mes, hoja, seccion, []
    if not archivo.archivo.storage.exists(archivo.archivo.name):
        raise Http404(f"No existe el archivo guardado para {archivo.nombre_original}.")

    try:
        hojas = listar_hojas_archivo(archivo)
        codigos_hojas = {item['codigo'] for item in hojas}
        if not hoja and hojas:
            hoja = hojas[0]['codigo']
        if hoja and hoja not in codigos_hojas:
            raise Http404("La hoja REM seleccionada no existe en el archivo del período.")
        if not hoja:
            return ano, mes, hoja, seccion, []
        detalle = _analizar_sin_totales(archivo, hoja)
    except (OSError, BadZipFile, InvalidFileException, ValueError) as exc:
        raise Http404(f"No se pudo analizar {archivo.nombre_original}: {exc}") from exc

    secciones_disponibles = {
        item['titulo']
        for item in detalle['secciones']
        if any(
            tabla['filas']
            or tabla.get('es_seccion_a06_a3')
            or tabla.get('es_seccion_a06_b1')
            or tabla.get('es_seccion_a06_a2')
            for tabla in item['tablas']
        )
    }
    if seccion and seccion not in secciones_disponibles:
        raise Http404("La sección seleccionada no existe en la hoja REM.")
    mediciones = _construir_avances_rem(detalle, ano, mes, hoja, seccion)
    return ano, mes, hoja, seccion, mediciones


def _exportar_excel_jefatura(request, perfil):
    datos = _datos_dashboard_jefatura(request, perfil)
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = f"Metas REM {datos['mes_filtro']}-{datos['ano_filtro']}"
    headers = [
        "Código Meta", "Programa", "Indicador", "Numerador", "Denominador",
        "Resultado", "Meta Esperada", "% Cumplimiento", "Estado",
    ]
    worksheet.append(headers)
    for medicion in datos['mediciones']:
        estado = (
            "CUMPLIDA" if medicion.cumplida
            else "EN RIESGO" if medicion.en_riesgo
            else "NO CUMPLIDA"
        )
        worksheet.append([
            medicion.indicador.meta.codigo,
            medicion.indicador.meta.programa.nombre,
            medicion.indicador.nombre,
            float(medicion.valor_numerador),
            float(medicion.valor_denominador) if medicion.valor_denominador is not None else "",
            float(medicion.resultado_calculado),
            float(medicion.meta_esperada),
            float(medicion.porcentaje_cumplimiento),
            estado,
        ])
    for column in worksheet.columns:
        worksheet.column_dimensions[get_column_letter(column[0].column)].width = max(
            max(len(str(cell.value or '')) for cell in column) + 2,
            12,
        )

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = (
        f"attachment; filename=\"CESFAM_Metas_{datos['ano_filtro']}_M{datos['mes_filtro']}.xlsx\""
    )
    registrar_evento(
        accion='EXPORTAR_EXCEL',
        modulo='Reportes',
        descripcion=(
            f"Exportación de reporte del programa (Mes {datos['mes_filtro']}/"
            f"{datos['ano_filtro']}, {datos['mediciones'].count()} registros)."
        ),
        request=request,
    )
    workbook.save(response)
    return response


@login_required
def exportar_excel(request):
    """
    Exportación de reportes a archivo Excel .xlsx con formato institucional (RF-09).
    """
    perfil = getattr(request.user, 'perfil', None)
    if perfil and perfil.es_jefe_programa:
        return _exportar_excel_jefatura(request, perfil)
    ano, mes, hoja, seccion, mediciones = _datos_avance_exportacion(request)

    # Crear libro de Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Avance REM {mes}-{ano}"

    # Estilos institucionales
    font_titulo = Font(name="Calibri", size=15, bold=True, color="1E3A8A")
    font_subtitulo = Font(name="Calibri", size=10, italic=True, color="4B5563")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
    
    fill_cumplida = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    fill_riesgo = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_nocumple = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D1D5DB'),
        right=Side(style='thin', color='D1D5DB'),
        top=Side(style='thin', color='D1D5DB'),
        bottom=Side(style='thin', color='D1D5DB')
    )

    # Encabezado institucional
    ws['A1'] = "CESFAM SANTA ROSA - TEMUCO"
    ws['A1'].font = font_titulo
    ws['A2'] = f"Avance mensual REM - Período: Mes {mes} / {ano} - Hoja {hoja}"
    ws['A2'].font = font_subtitulo
    ws['A3'] = f"Generado el {timezone.now().strftime('%d/%m/%Y %H:%M:%S')} por {request.user.get_full_name() or request.user.username}"
    ws['A3'].font = font_subtitulo

    # Cabeceras de tabla
    headers = [
        "Sección REM", "Tipo de control", "Total del mes",
        "Meta mensual", "Avance mensual (%)", "Estado"
    ]
    
    row_num = 5
    for col_idx, header_text in enumerate(headers, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=header_text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    # Llenado de filas
    for m in mediciones:
        row_num += 1
        estado_str = (
            "CUMPLIDA" if m['cumplida']
            else "EN RIESGO" if m['en_riesgo']
            else "NO CUMPLIDA"
        )
        fill_estado = (
            fill_cumplida if m['cumplida']
            else fill_riesgo if m['en_riesgo']
            else fill_nocumple
        )

        valores = [
            m['seccion'],
            m['tipo_control'],
            float(m['total']),
            float(m['meta']),
            f"{m['porcentaje']:.1f}%",
            estado_str
        ]

        for col_idx, val in enumerate(valores, 1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.border = thin_border
            if col_idx in [3, 4, 5, 6]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if col_idx == 6:
                cell.fill = fill_estado
                cell.font = Font(bold=True)

    # Ajustar ancho de columnas
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    # Auditoría
    registrar_evento(
        accion='EXPORTAR_EXCEL',
        modulo='Reportes',
        descripcion=f"Exportación de avance REM a Excel (Mes {mes}/{ano}, hoja {hoja}, {len(mediciones)} controles).",
        request=request
    )

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="CESFAM_Avance_REM_{ano}_M{mes}.xlsx"'
    wb.save(response)
    return response


@login_required
def exportar_csv(request):
    """
    Exportación de datos a CSV con codificación UTF-8 compatible con Excel (RF-09).
    """
    perfil = getattr(request.user, 'perfil', None)
    if perfil and perfil.es_jefe_programa:
        datos = _datos_dashboard_jefatura(request, perfil)
        mediciones = datos['mediciones']
        ano = datos['ano_filtro']
        mes = datos['mes_filtro']
        response = HttpResponse(content_type='text/csv; charset=utf-8')
        response['Content-Disposition'] = (
            f'attachment; filename="CESFAM_Metas_{ano}_M{mes}.csv"'
        )
        response.write('\ufeff')
        writer = csv.writer(response, delimiter=';')
        writer.writerow([
            "Codigo_Meta", "Programa", "Indicador", "Ano", "Mes",
            "Numerador", "Denominador", "Resultado_Obtenido_Pct",
            "Meta_Esperada_Pct", "Cumplimiento_Meta_Pct", "Estado",
        ])
        for medicion in mediciones:
            estado = (
                "CUMPLIDA" if medicion.cumplida
                else "EN RIESGO" if medicion.en_riesgo
                else "NO CUMPLIDA"
            )
            writer.writerow([
                medicion.indicador.meta.codigo,
                medicion.indicador.meta.programa.nombre,
                medicion.indicador.nombre,
                ano,
                mes,
                medicion.valor_numerador,
                medicion.valor_denominador if medicion.valor_denominador is not None else "",
                medicion.resultado_calculado,
                medicion.meta_esperada,
                medicion.porcentaje_cumplimiento,
                estado,
            ])
        registrar_evento(
            accion='EXPORTAR_CSV',
            modulo='Reportes',
            descripcion=(
                f"Exportación de reporte del programa (Mes {mes}/{ano}, "
                f"{mediciones.count()} registros)."
            ),
            request=request,
        )
        return response

    ano, mes, hoja, seccion, mediciones = _datos_avance_exportacion(request)

    response = HttpResponse(content_type='text/csv; charset=utf-8')
    response['Content-Disposition'] = f'attachment; filename="CESFAM_Avance_REM_{ano}_M{mes}.csv"'
    # UTF-8 BOM para que Excel en Windows reconozca tildes y caracteres en español
    response.write('\ufeff')

    writer = csv.writer(response, delimiter=';')
    writer.writerow([
        "Ano", "Mes", "Hoja_REM", "Seccion_REM", "Tipo_Control",
        "Total_Mes", "Meta_Mensual", "Avance_Mensual_Pct", "Estado"
    ])

    for m in mediciones:
        estado = (
            "CUMPLIDA" if m['cumplida']
            else "EN RIESGO" if m['en_riesgo']
            else "NO CUMPLIDA"
        )
        writer.writerow([
            ano,
            mes,
            hoja,
            m['seccion'],
            m['tipo_control'],
            m['total'],
            m['meta'],
            round(m['porcentaje'], 1),
            estado
        ])

    registrar_evento(
        accion='EXPORTAR_CSV',
        modulo='Reportes',
        descripcion=f"Exportación de avance REM a CSV (Mes {mes}/{ano}, hoja {hoja}, {len(mediciones)} controles).",
        request=request
    )

    return response
