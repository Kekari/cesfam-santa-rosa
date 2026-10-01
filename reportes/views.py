import csv
from decimal import Decimal
from django.shortcuts import render
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse, JsonResponse
from django.db.models import Avg, Count, Q
from django.utils import timezone
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta
from rem_loader.models import RegistroMedicionREM, ArchivoREM
from auditoria.models import registrar_evento

@login_required
def dashboard_view(request):
    perfil = getattr(request.user, 'perfil', None)
    
    # Parámetros de filtro
    ano_actual = timezone.now().year
    ano_filtro = int(request.GET.get('ano', 2026))
    mes_filtro = request.GET.get('mes', '')
    mes_filtro = int(mes_filtro) if mes_filtro.isdigit() else 3 # Mes 3 por defecto
    programa_filtro = request.GET.get('programa', '')

    # Filtrado de programas según permisos de rol
    programas_qs = ProgramaSalud.objects.filter(activo=True)
    if perfil and perfil.es_jefe_programa:
        prog_asignado = perfil.programa_asignado
        if prog_asignado:
            programas_qs = programas_qs.filter(Q(id=prog_asignado.id) | Q(es_transversal=True))
            if not programa_filtro:
                programa_filtro = str(prog_asignado.id)
        else:
            programas_qs = programas_qs.filter(es_transversal=True)

    # Filtrar mediciones
    mediciones_qs = RegistroMedicionREM.objects.filter(
        ano=ano_filtro,
        mes=mes_filtro
    ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if programa_filtro:
        mediciones_qs = mediciones_qs.filter(indicador__meta__programa_id=programa_filtro)
    elif perfil and perfil.es_jefe_programa:
        # Restringir mediciones a programas permitidos
        prog_ids = list(programas_qs.values_list('id', flat=True))
        mediciones_qs = mediciones_qs.filter(indicador__meta__programa_id__in=prog_ids)

    # Métricas de resumen
    total_indicadores = mediciones_qs.count()
    cumplidas_count = mediciones_qs.filter(cumplida=True).count()
    en_riesgo_count = mediciones_qs.filter(en_riesgo=True).count()
    no_cumplidas_count = total_indicadores - cumplidas_count - en_riesgo_count
    if no_cumplidas_count < 0:
        no_cumplidas_count = 0

    promedio_cumplimiento = mediciones_qs.aggregate(avg=Avg('porcentaje_cumplimiento'))['avg'] or 0
    promedio_cumplimiento = round(promedio_cumplimiento, 1)

    tasa_cumplimiento = round((cumplidas_count / total_indicadores * 100), 1) if total_indicadores > 0 else 0

    # Preparar datos para los gráficos de Chart.js
    chart_labels = []
    chart_obtenido = []
    chart_meta = []
    
    for m in mediciones_qs:
        nombre_corto = f"{m.indicador.codigo}: {m.indicador.meta.nombre[:25]}..."
        chart_labels.append(nombre_corto)
        chart_obtenido.append(float(m.resultado_calculado))
        chart_meta.append(float(m.meta_esperada))

    # Gráfico de tendencia mensual (evolución del año para el programa o promedio)
    tendencia_labels = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic']
    tendencia_valores = []
    for mes_idx in range(1, 13):
        qs_m = RegistroMedicionREM.objects.filter(ano=ano_filtro, mes=mes_idx)
        if programa_filtro:
            qs_m = qs_m.filter(indicador__meta__programa_id=programa_filtro)
        elif perfil and perfil.es_jefe_programa:
            prog_ids = list(programas_qs.values_list('id', flat=True))
            qs_m = qs_m.filter(indicador__meta__programa_id__in=prog_ids)
            
        prom_m = qs_m.aggregate(avg=Avg('porcentaje_cumplimiento'))['avg']
        tendencia_valores.append(round(float(prom_m), 1) if prom_m is not None else None)

    # Años disponibles para selector
    anos_disponibles = list(RegistroMedicionREM.objects.values_list('ano', flat=True).distinct().order_by('-ano'))
    if not anos_disponibles:
        anos_disponibles = [2026, 2025]

    meses_lista = [
        (1, 'Enero'), (2, 'Febrero'), (3, 'Marzo'), (4, 'Abril'),
        (5, 'Mayo'), (6, 'Junio'), (7, 'Julio'), (8, 'Agosto'),
        (9, 'Septiembre'), (10, 'Octubre'), (11, 'Noviembre'), (12, 'Diciembre')
    ]

    context = {
        'mediciones': mediciones_qs,
        'total_indicadores': total_indicadores,
        'cumplidas_count': cumplidas_count,
        'en_riesgo_count': en_riesgo_count,
        'no_cumplidas_count': no_cumplidas_count,
        'promedio_cumplimiento': promedio_cumplimiento,
        'tasa_cumplimiento': tasa_cumplimiento,
        'programas': programas_qs,
        'anos_disponibles': anos_disponibles,
        'meses_lista': meses_lista,
        'ano_filtro': ano_filtro,
        'mes_filtro': mes_filtro,
        'programa_filtro': int(programa_filtro) if programa_filtro else None,
        # Gráficos
        'chart_labels': chart_labels,
        'chart_obtenido': chart_obtenido,
        'chart_meta': chart_meta,
        'tendencia_labels': tendencia_labels,
        'tendencia_valores': tendencia_valores,
    }
    return render(request, 'reportes/dashboard.html', context)


@login_required
def reporte_comparativo_view(request):
    """
    Reporte comparativo histórico respecto a años anteriores (RF-07).
    """
    perfil = getattr(request.user, 'perfil', None)
    programas_qs = ProgramaSalud.objects.filter(activo=True)
    if perfil and perfil.es_jefe_programa:
        prog_asignado = perfil.programa_asignado
        if prog_asignado:
            programas_qs = programas_qs.filter(Q(id=prog_asignado.id) | Q(es_transversal=True))
        else:
            programas_qs = programas_qs.filter(es_transversal=True)

    indicador_id = request.GET.get('indicador', '')
    indicadores_qs = IndicadorMeta.objects.filter(activo=True).select_related('meta', 'meta__programa')
    if perfil and perfil.es_jefe_programa:
        prog_ids = list(programas_qs.values_list('id', flat=True))
        indicadores_qs = indicadores_qs.filter(meta__programa_id__in=prog_ids)

    indicador_seleccionado = None
    if indicador_id:
        indicador_seleccionado = IndicadorMeta.objects.filter(id=indicador_id).first()
    elif indicadores_qs.exists():
        indicador_seleccionado = indicadores_qs.first()

    comparativa_datos = []
    if indicador_seleccionado:
        # Obtener datos de los últimos 3 años (2024, 2025, 2026)
        anos = [2024, 2025, 2026]
        for ano in anos:
            mediciones_ano = RegistroMedicionREM.objects.filter(
                indicador=indicador_seleccionado,
                ano=ano
            ).order_by('mes')
            
            mensual_vals = [None] * 12
            for m in mediciones_ano:
                if 1 <= m.mes <= 12:
                    mensual_vals[m.mes - 1] = float(m.resultado_calculado)

            prom = mediciones_ano.aggregate(avg=Avg('resultado_calculado'))['avg']
            prom_val = round(float(prom), 1) if prom is not None else 0

            comparativa_datos.append({
                'ano': ano,
                'valores': mensual_vals,
                'promedio': prom_val,
                'meta': float(indicador_seleccionado.meta.meta_esperada)
            })

    return render(request, 'reportes/comparativo.html', {
        'indicadores': indicadores_qs,
        'indicador_seleccionado': indicador_seleccionado,
        'comparativa_datos': comparativa_datos,
    })


@login_required
def exportar_excel(request):
    """
    Exportación de reportes a archivo Excel .xlsx con formato institucional (RF-09).
    """
    perfil = getattr(request.user, 'perfil', None)
    ano = int(request.GET.get('ano', 2026))
    mes = int(request.GET.get('mes', 3))
    programa_id = request.GET.get('programa', '')

    mediciones_qs = RegistroMedicionREM.objects.filter(
        ano=ano,
        mes=mes
    ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if programa_id:
        mediciones_qs = mediciones_qs.filter(indicador__meta__programa_id=programa_id)
    elif perfil and perfil.es_jefe_programa:
        prog_asignado = perfil.programa_asignado
        if prog_asignado:
            mediciones_qs = mediciones_qs.filter(Q(indicador__meta__programa=prog_asignado) | Q(indicador__meta__programa__es_transversal=True))
        else:
            mediciones_qs = mediciones_qs.filter(indicador__meta__programa__es_transversal=True)

    # Crear libro de Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Metas REM {mes}-{ano}"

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
    ws['A2'] = f"Reporte de Cumplimiento de Metas Sanitarias - Período: Mes {mes} / {ano}"
    ws['A2'].font = font_subtitulo
    ws['A3'] = f"Generado el {timezone.now().strftime('%d/%m/%Y %H:%M:%S')} por {request.user.get_full_name() or request.user.username}"
    ws['A3'].font = font_subtitulo

    # Cabeceras de tabla
    headers = [
        "Código Meta", "Programa de Salud", "Indicador", "Numerador",
        "Denominador", "Resultado Obtenido", "Meta Esperada", "% Cumplimiento", "Estado de Meta"
    ]
    
    row_num = 5
    for col_idx, header_text in enumerate(headers, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=header_text)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    # Llenado de filas
    for m in mediciones_qs:
        row_num += 1
        estado_str = "CUMPLIDA" if m.cumplida else ("EN RIESGO" if m.en_riesgo else "NO CUMPLIDA")
        fill_estado = fill_cumplida if m.cumplida else (fill_riesgo if m.en_riesgo else fill_nocumple)

        valores = [
            m.indicador.meta.codigo,
            m.indicador.meta.programa.nombre,
            m.indicador.nombre,
            float(m.valor_numerador),
            float(m.valor_denominador) if m.valor_denominador is not None else "N/A",
            f"{m.resultado_calculado}%",
            f"{m.meta_esperada}%",
            f"{m.porcentaje_cumplimiento}%",
            estado_str
        ]

        for col_idx, val in enumerate(valores, 1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.border = thin_border
            if col_idx in [1, 4, 5, 6, 7, 8, 9]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if col_idx == 9:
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
        descripcion=f"Exportación de reporte a Excel (Mes {mes}/{ano}, {mediciones_qs.count()} registros).",
        request=request
    )

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="CESFAM_Metas_{ano}_M{mes}.xlsx"'
    wb.save(response)
    return response


@login_required
def exportar_csv(request):
    """
    Exportación de datos a CSV con codificación UTF-8 compatible con Excel (RF-09).
    """
    perfil = getattr(request.user, 'perfil', None)
    ano = int(request.GET.get('ano', 2026))
    mes = int(request.GET.get('mes', 3))
    programa_id = request.GET.get('programa', '')

    mediciones_qs = RegistroMedicionREM.objects.filter(
        ano=ano,
        mes=mes
    ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if programa_id:
        mediciones_qs = mediciones_qs.filter(indicador__meta__programa_id=programa_id)
    elif perfil and perfil.es_jefe_programa:
        prog_asignado = perfil.programa_asignado
        if prog_asignado:
            mediciones_qs = mediciones_qs.filter(Q(indicador__meta__programa=prog_asignado) | Q(indicador__meta__programa__es_transversal=True))
        else:
            mediciones_qs = mediciones_qs.filter(indicador__meta__programa__es_transversal=True)

    response = HttpResponse(content_type='text/csv; charset=utf-8')
    response['Content-Disposition'] = f'attachment; filename="CESFAM_Metas_{ano}_M{mes}.csv"'
    # UTF-8 BOM para que Excel en Windows reconozca tildes y caracteres en español
    response.write('\ufeff')

    writer = csv.writer(response, delimiter=';')
    writer.writerow([
        "Codigo_Meta", "Programa", "Indicador", "Ano", "Mes",
        "Numerador", "Denominador", "Resultado_Obtenido_Pct",
        "Meta_Esperada_Pct", "Cumplimiento_Meta_Pct", "Cumplida", "En_Riesgo", "Estado"
    ])

    for m in mediciones_qs:
        estado = "CUMPLIDA" if m.cumplida else ("EN RIESGO" if m.en_riesgo else "NO CUMPLIDA")
        writer.writerow([
            m.indicador.meta.codigo,
            m.indicador.meta.programa.nombre,
            m.indicador.nombre,
            m.ano,
            m.mes,
            m.valor_numerador,
            m.valor_denominador if m.valor_denominador is not None else "",
            m.resultado_calculado,
            m.meta_esperada,
            m.porcentaje_cumplimiento,
            "SI" if m.cumplida else "NO",
            "SI" if m.en_riesgo else "NO",
            estado
        ])

    registrar_evento(
        accion='EXPORTAR_CSV',
        modulo='Reportes',
        descripcion=f"Exportación de datos a CSV (Mes {mes}/{ano}, {mediciones_qs.count()} registros).",
        request=request
    )

    return response
