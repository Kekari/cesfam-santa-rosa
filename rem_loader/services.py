import openpyxl
from decimal import Decimal
from django.utils import timezone
from metas.models import IndicadorMeta, MapeoCeldaREM
from .models import ArchivoREM, RegistroMedicionREM
from auditoria.models import registrar_evento

def parsear_valor_celda(celda_val):
    """Convierte el valor de una celda de Excel a Decimal limpio."""
    if celda_val is None:
        return Decimal('0.00')
    if isinstance(celda_val, (int, float)):
        return Decimal(str(celda_val))
    if isinstance(celda_val, Decimal):
        return celda_val
    try:
        # Limpieza de strings numéricos con formato chileno o comas
        val_str = str(celda_val).strip().replace(' ', '').replace('$', '').replace('%', '')
        if ',' in val_str and '.' in val_str:
            val_str = val_str.replace('.', '').replace(',', '.')
        elif ',' in val_str:
            val_str = val_str.replace(',', '.')
        return Decimal(val_str)
    except Exception:
        return Decimal('0.00')

def procesar_archivo_rem(archivo_rem_id, request=None):
    """
    Lee dinámicamente el archivo Excel REM y calcula los indicadores y metas
    según la parametrización de celdas vigente (RF-03, RF-04, RF-11).
    """
    try:
        archivo_rem = ArchivoREM.objects.get(id=archivo_rem_id)
    except ArchivoREM.DoesNotExist:
        return False, "El archivo REM no existe."

    ruta_archivo = archivo_rem.archivo.path
    ano = archivo_rem.ano
    mes = archivo_rem.mes

    log_lineas = []
    log_lineas.append(f"Iniciando procesamiento de archivo: {archivo_rem.nombre_original}")
    log_lineas.append(f"Período: Mes {mes} / Año {ano}")

    try:
        # Abrir libro con openpyxl en modo data_only para obtener valores calculados
        wb = openpyxl.load_workbook(ruta_archivo, data_only=True)
    except Exception as e:
        error_msg = f"Error al abrir el archivo Excel: {str(e)}"
        archivo_rem.log_procesamiento = error_msg
        archivo_rem.procesado = False
        archivo_rem.save()
        return False, error_msg

    hojas_disponibles = wb.sheetnames
    log_lineas.append(f"Hojas encontradas en el archivo: {', '.join(hojas_disponibles)}")

    # Buscar mapeos de celdas activos para este año y mes
    mapeos = MapeoCeldaREM.objects.filter(
        activo=True,
        ano=ano,
        mes_desde__lte=mes,
        mes_hasta__gte=mes
    ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if not mapeos.exists():
        # Fallback a mapeos del año sin restricción de mes
        mapeos = MapeoCeldaREM.objects.filter(
            activo=True,
            ano=ano
        ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if not mapeos.exists():
        # Fallback al último mapeo activo
        mapeos = MapeoCeldaREM.objects.filter(
            activo=True
        ).select_related('indicador', 'indicador__meta', 'indicador__meta__programa')

    if not mapeos.exists():
        wb.close()
        msg = ("Archivo cargado correctamente y disponible para Análisis y Progresión REM. "
               "No hay mapeos de celdas configurados, por lo que no se calcularon indicadores.")
        log_lineas.append(msg)
        archivo_rem.log_procesamiento = "\n".join(log_lineas)
        archivo_rem.procesado = True
        archivo_rem.total_indicadores_calculados = 0
        archivo_rem.save()
        return True, msg

    procesados_ok = 0
    errores_count = 0

    # Diccionario para matching flexible de nombres de hojas
    hojas_dict = {h.strip().upper(): h for h in hojas_disponibles}

    for mapeo in mapeos:
        indicador = mapeo.indicador
        meta = indicador.meta
        nombre_hoja_buscada = mapeo.nombre_hoja.strip().upper()

        sheet_real_name = hojas_dict.get(nombre_hoja_buscada)
        if not sheet_real_name:
            # Búsqueda parcial si no coincide exacto
            for h_norm, h_real in hojas_dict.items():
                if nombre_hoja_buscada in h_norm or h_norm in nombre_hoja_buscada:
                    sheet_real_name = h_real
                    break

        if not sheet_real_name:
            # Si no se encuentra, usar la primera hoja por defecto si sólo hay una
            if len(hojas_disponibles) == 1:
                sheet_real_name = hojas_disponibles[0]
            else:
                log_lineas.append(f"[ALERTA] Indicador {indicador.codigo}: No se encontró la hoja '{mapeo.nombre_hoja}'. Se omite.")
                errores_count += 1
                continue

        sheet = wb[sheet_real_name]

        try:
            val_num_raw = sheet[mapeo.celda_numerador].value
            val_numerador = parsear_valor_celda(val_num_raw)
        except Exception as e:
            log_lineas.append(f"[ERROR] Celda numerador {mapeo.celda_numerador} en {sheet_real_name}: {str(e)}")
            val_numerador = Decimal('0.00')

        val_denominador = None
        if mapeo.celda_denominador:
            try:
                val_den_raw = sheet[mapeo.celda_denominador].value
                val_denominador = parsear_valor_celda(val_den_raw)
            except Exception as e:
                log_lineas.append(f"[ERROR] Celda denominador {mapeo.celda_denominador} en {sheet_real_name}: {str(e)}")
                val_denominador = Decimal('0.00')

        # Cálculo según fórmula
        meta_esperada = meta.meta_esperada or Decimal('80.00')
        resultado_calculado = Decimal('0.00')

        if indicador.tipo_formula == 'PORCENTAJE':
            if val_denominador and val_denominador > 0:
                resultado_calculado = (val_numerador / val_denominador) * Decimal('100.00')
            else:
                resultado_calculado = Decimal('0.00')
        elif indicador.tipo_formula == 'TASA':
            if val_denominador and val_denominador > 0:
                resultado_calculado = (val_numerador / val_denominador) * Decimal('1000.00')
            else:
                resultado_calculado = Decimal('0.00')
        else: # DIRECTO o SUMA
            resultado_calculado = val_numerador

        resultado_calculado = round(resultado_calculado, 2)

        # % Cumplimiento respecto a la meta
        if meta_esperada > 0:
            porcentaje_cumplimiento = round((resultado_calculado / meta_esperada) * Decimal('100.00'), 2)
        else:
            porcentaje_cumplimiento = Decimal('100.00') if resultado_calculado >= meta_esperada else Decimal('0.00')
        # La columna admite hasta 99999.99 (DECIMAL(7,2))
        porcentaje_cumplimiento = min(porcentaje_cumplimiento, Decimal('99999.99'))

        cumplida = resultado_calculado >= meta_esperada
        # En riesgo si está entre el 80% y el 99.9% de la meta esperada
        umbral_riesgo = meta_esperada * Decimal('0.85')
        en_riesgo = (not cumplida) and (resultado_calculado >= umbral_riesgo)

        # Guardar o actualizar registro de medición
        registro, created = RegistroMedicionREM.objects.update_or_create(
            indicador=indicador,
            ano=ano,
            mes=mes,
            defaults={
                'archivo_rem': archivo_rem,
                'valor_numerador': val_numerador,
                'valor_denominador': val_denominador,
                'resultado_calculado': resultado_calculado,
                'meta_esperada': meta_esperada,
                'porcentaje_cumplimiento': porcentaje_cumplimiento,
                'cumplida': cumplida,
                'en_riesgo': en_riesgo,
            }
        )

        accion_str = "Creado" if created else "Actualizado"
        log_lineas.append(
            f"[{accion_str}] {indicador.codigo} ({meta.nombre[:30]}...): "
            f"Num={val_numerador}, Denom={val_denominador} => Res={resultado_calculado}% (Meta={meta_esperada}%, Cumplida={cumplida})"
        )
        procesados_ok += 1

    wb.close()

    archivo_rem.procesado = (procesados_ok > 0)
    archivo_rem.total_indicadores_calculados = procesados_ok
    log_lineas.append(f"Procesamiento finalizado. Total calculados: {procesados_ok}. Errores/Omitidos: {errores_count}.")
    archivo_rem.log_procesamiento = "\n".join(log_lineas)
    archivo_rem.save()

    # Registrar evento de auditoría
    registrar_evento(
        accion='CARGA_REM',
        modulo='REM',
        descripcion=f"Procesado archivo '{archivo_rem.nombre_original}' para mes {mes}/{ano}. Total indicadores calculados: {procesados_ok}.",
        request=request,
        usuario=archivo_rem.subido_por
    )

    return True, f"Procesamiento completado con éxito. Se calcularon {procesados_ok} indicadores."
