import re
import unicodedata
from collections import Counter
from decimal import Decimal, InvalidOperation

import openpyxl


REM_SHEET_NAME = re.compile(r'^(?:REM[- ]?)?[A-Z]\s*\d+\s*[A-Z]*$', re.IGNORECASE)
REM_TITLE_CODE = re.compile(r'\bREM[- ]*([A-Z]\s*\d+(?:\s*[A-Z]+)?)', re.IGNORECASE)
DEMOGRAPHIC_MARKERS = {
    'pueblos_originarios': ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS'),
    'migrantes': ('MIGRANTE', 'MIGRANTES'),
}
PRECONCEPCIONAL_COLUMN_MARKERS = (
    ('control_con_acompanante', 'Control con acompañante', ('CONTROL CON PAREJA, FAMILIAR U OTRO',)),
    ('acompanamiento_parental', 'Acompañamiento Parental', ('CONTROL DE DIADA CON PRESENCIA DEL PADRE',)),
    ('espacios_amigables', 'Espacios Amigables/Adolescentes', ('ESPACIOS AMIGABLES',)),
    ('sename', 'SENAME', ('SENAME/',)),
    ('mejor_ninez', 'Mejor Niñez', ('SERVICIO NACIONAL PROTECCION ESPECIALIZADA',)),
    ('personas_discapacidad', 'Personas con discapacidad', ('PERSONAS CON DISCAPACIDAD',)),
    ('pueblos_originarios', 'Pueblos originarios', ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')),
    ('migrantes', 'Migrantes', ('MIGRANTE', 'MIGRANTES')),
)
HEADER_MARKERS = (
    'TIPO', 'ACTIVIDAD', 'PROFESIONAL', 'ESPECIALIDAD', 'ESTADO',
    'RESULTADO', 'AREA', 'EXAMEN', 'PRESTACION', 'PROCEDIMIENTO',
    'ATENCION', 'CONTROL',
)


def _normalized_text(value):
    if not isinstance(value, str):
        return ''
    decomposed = unicodedata.normalize('NFKD', value)
    return ''.join(char for char in decomposed if not unicodedata.combining(char)).upper().strip()


def _number(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    if isinstance(value, str):
        normalized = value.strip().replace(' ', '').replace('$', '')
        if not normalized:
            return None
        if ',' in normalized and '.' in normalized:
            normalized = normalized.replace('.', '').replace(',', '.')
        elif ',' in normalized:
            normalized = normalized.replace(',', '.')
        try:
            return Decimal(normalized)
        except InvalidOperation:
            return None
    return None


def _zero_or_format(value):
    number = _number(value)
    return _format_number(number) if number is not None else '0'


def es_hoja_rem(nombre_hoja):
    return bool(REM_SHEET_NAME.fullmatch(nombre_hoja.strip()))


def _codigo_rem(nombre_hoja, titulo):
    nombre_normalizado = _normalized_text(nombre_hoja)
    if nombre_normalizado.startswith('REM'):
        nombre_normalizado = nombre_normalizado[3:]
    codigo_nombre = re.sub(r'[^A-Z0-9]', '', nombre_normalizado)
    if re.fullmatch(r'[A-Z]\d+[A-Z]*', codigo_nombre):
        return codigo_nombre

    coincidencia = REM_TITLE_CODE.search(titulo or '')
    if coincidencia:
        codigo_titulo = re.sub(r'[^A-Z0-9]', '', _normalized_text(coincidencia.group(1)))
        if re.fullmatch(r'[A-Z]\d+[A-Z]*', codigo_titulo):
            return codigo_titulo
    return nombre_hoja


def listar_hojas_rem(workbook):
    hojas = []
    for nombre in workbook.sheetnames:
        if not es_hoja_rem(nombre):
            continue
        hoja = workbook[nombre]
        titulo = hoja['A6'].value
        titulo_display = str(titulo).strip() if titulo else nombre
        hojas.append({
            'nombre': nombre,
            'codigo': _codigo_rem(nombre, titulo_display),
            'titulo': titulo_display,
        })
    return hojas


def listar_hojas_archivo(archivo_rem):
    with archivo_rem.archivo.open('rb') as source:
        workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
        try:
            return listar_hojas_rem(workbook)
        finally:
            workbook.close()


def analizar_archivo(archivo_rem, nombre_hoja, rango_etario=''):
    with archivo_rem.archivo.open('rb') as source:
        workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
        try:
            hojas = listar_hojas_rem(workbook)
            hoja = next(
                (
                    item['nombre'] for item in hojas
                    if item['nombre'] == nombre_hoja or item['codigo'] == nombre_hoja
                ),
                None,
            )
            if hoja is None:
                raise ValueError(f"La hoja {nombre_hoja} no existe en el archivo.")
            return parsear_hoja_rem(workbook[hoja], rango_etario=rango_etario)
        finally:
            workbook.close()


def _es_titulo_seccion(value):
    return _normalized_text(value).startswith('SECCI')


def _es_etiqueta_edad(value):
    normalized = _normalized_text(value)
    return bool(
        re.search(r'\b(?:ANOS?|MES(?:ES)?|DIA(?:S)?)\b', normalized)
        or re.match(r'^(?:MENOR(?:ES)?|MENOS)\b', normalized)
    )


def _find_total_column(row):
    for index, value in enumerate(row):
        text = _normalized_text(value)
        if text == 'TOTAL' or text.startswith('TOTAL '):
            return index
    return None


def _age_groups(rows, header_index, total_column):
    best_groups = []
    best_row_index = None
    for row_index in range(header_index, min(header_index + 3, len(rows))):
        row = rows[row_index]
        starts = [
            index for index, value in enumerate(row)
            if index >= total_column and _es_etiqueta_edad(value)
        ]
        if len(starts) > len(best_groups):
            best_groups = starts
            best_row_index = row_index

    if not best_groups:
        return [], None

    differences = [right - left for left, right in zip(best_groups, best_groups[1:])]
    default_width = Counter(differences).most_common(1)[0][0] if differences else 1
    groups = []
    for index, start in enumerate(best_groups):
        end = best_groups[index + 1] - 1 if index + 1 < len(best_groups) else start + default_width - 1
        label = str(rows[best_row_index][start]).strip()
        groups.append({
            'label': label,
            'columns': range(start, end + 1),
        })
    return groups, best_row_index


def _sex_label(value):
    normalized = _normalized_text(value)
    if normalized in {'HOMBRES', 'MASCULINO'}:
        return 'masculino'
    if normalized in {'MUJERES', 'FEMENINO'}:
        return 'femenino'
    return None


def _sex_columns(rows, age_groups, age_row_index, header_index=None):
    if not age_groups and header_index is None:
        return [], {}

    age_column_indexes = {
        column
        for group in age_groups
        for column in group['columns']
    }
    per_age_columns = []
    for group in age_groups:
        columns = {}
        for row_index in range(age_row_index, min(age_row_index + 3, len(rows))):
            row = rows[row_index]
            for column in group['columns']:
                if column < len(row):
                    sex = _sex_label(row[column])
                    if sex:
                        columns[sex] = column
            if len(columns) == 2:
                break
        per_age_columns.append(columns if len(columns) == 2 else {})

    overall_columns = {}
    search_start = age_row_index if age_row_index is not None else header_index
    search_end = (
        min(search_start + 3, len(rows))
        if search_start is not None
        else 0
    )
    for row_index in range(search_start or 0, search_end):
        row = rows[row_index]
        for column, value in enumerate(row):
            if column in age_column_indexes:
                continue
            sex = _sex_label(value)
            if sex:
                overall_columns[sex] = column
        if len(overall_columns) == 2:
            break

    return per_age_columns, overall_columns


def _header_details(row, total_column):
    nonempty_before_total = [
        (index, value) for index, value in enumerate(row[:total_column])
        if isinstance(value, str) and value.strip()
    ]
    label_column = 0
    for index, value in nonempty_before_total:
        if any(marker in _normalized_text(value) for marker in HEADER_MARKERS):
            label_column = index
            break
    else:
        if nonempty_before_total:
            label_column = nonempty_before_total[0][0]

    professional_column = next(
        (
            index for index, value in enumerate(row)
            if index != label_column and 'PROFESIONAL' in _normalized_text(value)
        ),
        None,
    )

    demographic_columns = {}
    for key, markers in DEMOGRAPHIC_MARKERS.items():
        demographic_columns[key] = [
            index for index, value in enumerate(row)
            if any(marker in _normalized_text(value) for marker in markers)
        ]

    label = str(row[label_column]).strip() if row[label_column] else 'Tipo de control / actividad'
    return label, label_column, professional_column, demographic_columns


def _section_a_additional_columns(row):
    columns = []
    for key, label, markers in PRECONCEPCIONAL_COLUMN_MARKERS:
        column_index = next(
            (
                index for index, value in enumerate(row)
                if isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in markers)
            ),
            None,
        )
        if column_index is not None:
            columns.append({'key': key, 'label': label, 'column': column_index})
    return sorted(columns, key=lambda item: item['column'])


def _section_b_additional_columns(row, age_row):
    columns = []
    excluded_age_columns = set()
    presence_parent_column = next(
        (
            index for index, value in enumerate(row)
            if isinstance(value, str)
            and 'CONTROL CON PRESENCIA DEL PADRE' in _normalized_text(value)
        ),
        None,
    )
    if presence_parent_column is not None:
        presence_age_markers = (
            ('MENOR1ANO', 'Control con presencia del padre (menor a 1 año)'),
            (
                '1ANOA3ANOS11MESES29DIAS',
                'Control con presencia del padre (1 año a 3 años 11 meses 29 días)',
            ),
        )
        for index, value in enumerate(age_row):
            if index < presence_parent_column or not isinstance(value, str):
                continue
            normalized_value = re.sub(r'[^A-Z0-9]', '', _normalized_text(value))
            for marker, label in presence_age_markers:
                if normalized_value.startswith(marker):
                    columns.append({
                        'key': f'control_padre_{index}',
                        'label': label,
                        'column': index,
                    })
                    excluded_age_columns.add(index)
                    break

    for key, label, markers in (
        ('sename', 'SENAME', ('SENAME/',)),
        ('mejor_ninez', 'Mejor Niñez', ('SERVICIO NACIONAL PROTECCION ESPECIALIZADA',)),
        ('pueblos_originarios', 'Pueblos originarios', ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')),
        ('migrantes', 'Migrantes', ('MIGRANTE', 'MIGRANTES')),
    ):
        column_index = next(
            (
                index for index, value in enumerate(row)
                if isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in markers)
            ),
            None,
        )
        if column_index is not None:
            columns.append({'key': key, 'label': label, 'column': column_index})

    return sorted(columns, key=lambda item: item['column']), excluded_age_columns


def _a08_additional_columns(header_row, age_row, subheader_row, age_groups):
    """Lee las columnas auxiliares a la derecha de los rangos en REM-A08."""
    if not age_groups:
        return []
    last_age_column = max(column for group in age_groups for column in group['columns'])
    width = max(len(header_row), len(age_row), len(subheader_row))
    parent = ''
    mid_parent = ''
    columns = []
    for column in range(last_age_column + 1, width):
        top = header_row[column] if column < len(header_row) else None
        sub = age_row[column] if column < len(age_row) else None
        subsub = subheader_row[column] if column < len(subheader_row) else None
        top = ' '.join(top.split()) if isinstance(top, str) and top.strip() else ''
        sub = ' '.join(sub.split()) if isinstance(sub, str) and sub.strip() else ''
        subsub = ' '.join(subsub.split()) if isinstance(subsub, str) and subsub.strip() else ''
        if top:
            parent = top
            mid_parent = ''
        if sub:
            mid_parent = sub
        if not top and not sub and not subsub:
            continue
        if subsub:
            columns.append({
                'key': f'a08_columna_{column}', 'grupo': parent or 'Otros datos',
                'label': f'{mid_parent} | {subsub}' if mid_parent else subsub,
                'column': column,
            })
        elif top and not sub:
            columns.append({
                'key': f'a08_columna_{column}', 'grupo': top,
                'label': '', 'column': column,
            })
        elif parent and parent != sub:
            columns.append({
                'key': f'a08_columna_{column}', 'grupo': parent,
                'label': sub, 'column': column,
            })
        else:
            columns.append({
                'key': f'a08_columna_{column}', 'grupo': sub or parent,
                'label': '', 'column': column,
            })
    return columns


def _a19b_tabular_section(rows, section_index, section_end):
    """Construye REM-A19b con sus encabezados agrupados y sin rangos etarios."""
    header_index = next((
        index for index in range(section_index + 1, section_end - 1)
        if rows[index]
        and any(
            isinstance(value, str) and 'TIPO DE ATENCION' in _normalized_text(value)
            for value in rows[index]
        )
        and rows[index + 1]
        and any(
            isinstance(value, str) and _normalized_text(value) == 'TOTAL AMBOS SEXOS'
            for value in rows[index + 1]
        )
    ), None)
    if header_index is None:
        return None

    header_row = rows[header_index]
    subheader_row = rows[header_index + 1]
    last_column = max(
        index
        for index in range(max(len(header_row), len(subheader_row)))
        if (
            index < len(header_row) and isinstance(header_row[index], str)
            and header_row[index].strip()
        ) or (
            index < len(subheader_row) and isinstance(subheader_row[index], str)
            and subheader_row[index].strip()
        )
    )

    columnas = []
    grupo_actual = ''
    for column in range(1, last_column + 1):
        top = header_row[column] if column < len(header_row) else None
        sub = subheader_row[column] if column < len(subheader_row) else None
        if isinstance(top, str) and top.strip():
            grupo_actual = ' '.join(top.split())
        label = ' '.join(sub.split()) if isinstance(sub, str) and sub.strip() else ''
        if not grupo_actual and not label:
            continue
        columnas.append({
            'key': f'a19b_columna_{column}',
            'grupo': grupo_actual or label,
            'label': label,
            'column': column,
        })

    filas = []
    filas_adicionales = []
    for row in rows[header_index + 2:section_end]:
        if not row or not isinstance(row[0], str) or not row[0].strip():
            continue
        label = row[0].strip()
        valores = [
            _format_number(_number(row[column]))
            if column < len(row) and _number(row[column]) is not None else '0'
            for column in range(1, last_column + 1)
        ]
        filas.append({
            'tipo_control': label,
            'profesional': '',
            'total': valores[0] if valores else '0',
            'rango_etario': 'Sin desglose etario',
        })
        filas_adicionales.append({
            'tipo_control': label,
            'profesional': '',
            'valores_columnas': valores,
        })

    return {
        'titulo': 'Tipo de atención',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [
            {key: value for key, value in column.items() if key != 'column'}
            for column in columnas
        ],
        'filas_adicionales': filas_adicionales,
        'es_rem_tabular': True,
    }


def _rem_tabular_por_seccion(rows, section_index, section_end, sheet_code=''):
    """Lee cuadros REM heterogéneos como matrices con encabezados horizontales."""
    titulo_seccion = _normalized_text(rows[section_index][0])
    es_a28_a11 = (
        sheet_code == 'A28'
        and titulo_seccion.startswith('SECCION A.11')
    )
    first_data_index = next((
        index for index in range(section_index + 1, section_end)
        if rows[index]
        and isinstance(rows[index][0], str)
        and rows[index][0].strip()
        and not rows[index][0].strip().startswith('*')
        and (
            any(_number(value) is not None for value in rows[index][1:])
            or not any(
                isinstance(value, str) and value.strip()
                for value in rows[index][1:]
            )
        )
    ), None)
    if first_data_index is None and es_a28_a11:
        first_data_index = next((
            index for index in range(section_index + 1, section_end)
            if any(_texto_celda(rows[index], column) for column in (0, 1))
            and not any(
                isinstance(value, str) and value.strip()
                for value in rows[index][2:]
            )
        ), None)
    if sheet_code in {'A32', 'A33', 'A34'}:
        search_end = first_data_index if first_data_index is not None else section_end
        first_label_only_index = next((
            index for index in range(section_index + 1, search_end)
            if any(_texto_celda(rows[index], column) for column in (0, 1))
            and not any(
                isinstance(value, str)
                and value.strip()
                and _number(value) is None
                for value in rows[index][2:]
            )
            and not any(
                _normalized_text(_texto_celda(rows[index], column))
                in {
                    'MODALIDAD', 'CAPACITACION', 'ACTIVIDAD', 'ACTIVIDADES',
                    'PROFESIONAL', 'PROFESIONALES', 'TIPO', 'TIPO DE CONSULTA',
                    'TALLERES', 'TOTAL',
                }
                for column in (0, 1)
            )
        ), None)
        if first_label_only_index is not None:
            first_data_index = first_label_only_index
    if first_data_index is None:
        return None

    header_rows = rows[section_index + 1:first_data_index]
    if not header_rows:
        return None
    last_column = max((
        column
        for row in header_rows
        for column, value in enumerate(row)
        if isinstance(value, str) and value.strip()
    ), default=0)
    if last_column == 0:
        return None

    es_a33_c = (
        sheet_code == 'A33'
        and titulo_seccion.startswith('SECCION C: EDUCACION')
    )
    es_a33_d = (
        sheet_code == 'A33'
        and titulo_seccion.startswith('SECCION D: CAPACITACIONES')
    )
    es_a34_d2 = (
        sheet_code == 'A34'
        and titulo_seccion.startswith('SECCION D.2:')
    )
    first_value_column = min((
        column
        for row in rows[first_data_index:section_end]
        for column, value in enumerate(row[1:last_column + 1], start=1)
        if _number(value) is not None
    ), default=1)
    first_value_column = min(first_value_column, last_column)
    if es_a33_d or es_a34_d2:
        first_value_column = 2
    if sheet_code == 'A31' and any(
        'TOTAL DE SESIONES GRUPALES' in _normalized_text(_texto_celda(row, 1))
        for row in header_rows
    ):
        first_value_column = 1
    if es_a28_a11 and first_value_column == 1:
        first_value_column = 2

    columnas = []
    grupo_actual = ''
    niveles_propagados = []
    for header_row in header_rows[1:]:
        nivel_actual = ''
        niveles_fila = {}
        for column in range(first_value_column, last_column + 1):
            value = header_row[column] if column < len(header_row) else None
            if isinstance(value, str) and value.strip():
                nivel_actual = ' '.join(value.split())
            if nivel_actual:
                niveles_fila[column] = nivel_actual
        niveles_propagados.append(niveles_fila)

    for column in range(first_value_column, last_column + 1):
        top = header_rows[0][column] if column < len(header_rows[0]) else None
        if isinstance(top, str) and top.strip():
            grupo_actual = ' '.join(top.split())
        niveles = [nivel[column] for nivel in niveles_propagados if column in nivel]
        label = ' · '.join(dict.fromkeys(niveles))
        if not grupo_actual and not label:
            continue
        columnas.append({
            'key': f'a21_columna_{column}',
            'grupo': grupo_actual or label,
            'label': label,
            'column': column,
        })

    filas = []
    filas_adicionales = []
    ultima_etiqueta = ''
    etiquetas_actuales = [''] * first_value_column
    if es_a33_c and first_value_column > 1:
        etiquetas_actuales[0] = _texto_celda(header_rows[0], 0)
    categoria_a29 = ''
    jerarquia_a29 = False
    for row_index, row in enumerate(
        rows[first_data_index:section_end], start=first_data_index
    ):
        if (
            sheet_code in {'A30AR', 'A31', 'A32', 'A33', 'A34'}
            and row_index == len(rows) - 1
            and _number(row[0]) is not None
        ):
            continue
        tiene_etiquetas = any(
            _texto_celda(row, column)
            for column in range(first_value_column)
        )
        tiene_descripcion_despues = any(
            isinstance(value, str) and value.strip()
            for value in row[first_value_column:]
        )
        if (
            not row
            or (isinstance(row[0], str) and row[0].strip().startswith('*'))
            or (
                not any(_number(value) is not None for value in row[1:])
                and any(
                    isinstance(value, str) and value.strip()
                    for value in row[1:]
                )
                and not (
                    es_a28_a11
                    and tiene_etiquetas
                    and not tiene_descripcion_despues
                )
                and not (
                    sheet_code in {'A32', 'A33', 'A34'}
                    and tiene_etiquetas
                    and not tiene_descripcion_despues
                )
            )
        ):
            continue
        tiene_valores = any(
            _number(value) is not None
            for value in row[first_value_column:]
        )
        etiqueta_a29 = _texto_celda(row, 0)
        if (
            sheet_code == 'A29'
            and first_value_column == 1
            and etiqueta_a29
            and not tiene_valores
        ):
            siguiente_con_datos = next((
                siguiente
                for siguiente in rows[row_index + 1:section_end]
                if siguiente and any(value is not None for value in siguiente)
            ), None)
            if (
                siguiente_con_datos
                and _texto_celda(siguiente_con_datos, 0)
                and any(
                    _number(value) is not None
                    for value in siguiente_con_datos[first_value_column:]
                )
            ):
                categoria_a29 = etiqueta_a29
                jerarquia_a29 = True
                continue
        etiquetas_fila = []
        for column in range(first_value_column):
            valor = _texto_celda(row, column)
            if valor:
                if etiquetas_actuales[column] != valor:
                    etiquetas_actuales[column] = valor
                    etiquetas_actuales[column + 1:] = [''] * (
                        first_value_column - column - 1
                    )
            etiquetas_fila.append(etiquetas_actuales[column])
        label_parts = [
            ' '.join(value.split())
            for value in row[:first_value_column]
            if isinstance(value, str) and value.strip()
        ]
        label = ' 0 '.join(label_parts)
        if label:
            ultima_etiqueta = label
        elif any(_number(value) is not None for value in row[1:]):
            label = ultima_etiqueta
        if not label:
            continue
        if sheet_code == 'A29' and first_value_column == 1:
            if _normalized_text(label).startswith('TOTAL'):
                etiquetas_a29 = [label, '']
                categoria_a29 = ''
            elif categoria_a29 and etiqueta_a29:
                etiquetas_a29 = [categoria_a29, etiqueta_a29]
            else:
                etiquetas_a29 = [etiqueta_a29 or label, '']
        else:
            etiquetas_a29 = []
        valores = []
        for columna in columnas:
            value = row[columna['column']] if columna['column'] < len(row) else None
            number = _number(value)
            valores.append(
                _format_number(number) if number is not None
                else (
                    ' '.join(value.split())
                    if isinstance(value, str) and value.strip()
                    else '' if es_a28_a11 else '0'
                )
            )
        filas.append({
            'tipo_control': label,
            'profesional': '',
            'total': valores[0] if valores else '0',
            'rango_etario': 'Sin desglose etario',
            **(
                {'categorias_jerarquicas': etiquetas_fila}
                if first_value_column > 1 else {}
            ),
            **(
                {'categorias_jerarquicas': etiquetas_a29}
                if jerarquia_a29 else {}
            ),
        })
        filas_adicionales.append({
            'tipo_control': label,
            'profesional': '',
            'valores_columnas': valores,
            **(
                {'categorias_jerarquicas': etiquetas_fila}
                if first_value_column > 1 else {}
            ),
            **(
                {'categorias_jerarquicas': etiquetas_a29}
                if jerarquia_a29 else {}
            ),
        })

    if not filas:
        return None
    tabla = {
        'titulo': 'Resumen de la sección',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [
            {key: value for key, value in columna.items() if key != 'column'}
            for columna in columnas
        ],
        'filas_adicionales': filas_adicionales,
        'es_rem_tabular': True,
    }
    if first_value_column > 1:
        tabla['columnas_etiqueta'] = [
            _texto_celda(header_rows[0], column)
            for column in range(first_value_column)
        ]
    elif jerarquia_a29:
        tabla['columnas_etiqueta'] = [
            _texto_celda(header_rows[0], 0),
            '',
        ]
    else:
        tabla['columnas_etiqueta'] = [
            _texto_celda(header_rows[0], 0) or 'Actividad',
        ]
    return tabla


def _section_c_additional_columns(row, overall_sex_columns):
    columns = [
        {
            'key': f'{sex}_total',
            'label': label,
            'column': column,
        }
        for sex, label in (
            ('masculino', 'Masculino'),
            ('femenino', 'Femenino'),
        )
        if (column := overall_sex_columns.get(sex)) is not None
    ]
    for key, label, markers in (
        ('pueblos_originarios', 'Pueblos originarios', ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')),
        ('migrantes', 'Migrantes', ('MIGRANTE', 'MIGRANTES')),
        ('extension_horaria_praps', 'Extensión Horaria (PRAPS)', ('EXTENSION HORARIA (PRAPS)', 'EXTENSION HORARIA')),
    ):
        column_index = next(
            (
                index for index, value in enumerate(row)
                if isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in markers)
            ),
            None,
        )
        if column_index is not None:
            columns.append({'key': key, 'label': label, 'column': column_index})
    return sorted(columns, key=lambda item: item['column'])


def _section_a04_additional_columns(row):
    """Columnas únicas y complementarias presentes en las distintas secciones de REM-A04."""
    columns = []
    for key, label, markers in (
        ('campana_invierno', 'Campaña de Invierno', ('CAMPANA DE INVIERNO', 'POR CAMPANA DE INVIERNO')),
        ('mejor_ninez', 'Servicio Nacional Protección Especializada', (
            'SERVICIO NACIONAL PROTECCION ESPECIALIZADA',
            'MEJOR NINEZ',
        )),
        ('sename', 'SENAME', ('SENAME/', 'NINEZ SENAME', 'SENAME')),
        ('migrantes', 'Migrantes', ('MIGRANTE', 'MIGRANTES')),
        ('pueblos_originarios', 'Pueblos originarios', ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')),
        ('identidad_trans_masculino', 'Transmasculino', (
            'TRANSMASCULINO',
            'TRANS MASCULINO',
        )),
        ('identidad_no_binario', 'No binarie', (
            'NO BINARIO',
            'NO BINARIE',
        )),
        ('personas_discapacidad', 'Personas con discapacidad', (
            'PERSONAS CON DISCAPACIDAD',
        )),
        ('espacios_amigables', 'Espacios Amigables/Adolescentes', (
            'ESPACIOS AMIGABLES',
        )),
    ):
        column_index = next(
            (
                index for index, value in enumerate(row)
                if isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in markers)
            ),
            None,
        )
        if column_index is not None:
            columns.append({'key': key, 'label': label, 'column': column_index})
    return sorted(columns, key=lambda item: item['column'])


def _section_d_table(rows, section_index, section_end):
    header_index = next(
        (
            index for index in range(section_index + 1, section_end)
            if any(
                isinstance(value, str)
                and 'LUGAR DEL CONTROL' in _normalized_text(value)
                for value in rows[index]
            )
        ),
        None,
    )
    if header_index is None:
        return None

    age_headers = {}
    for index in range(header_index, min(header_index + 3, section_end)):
        for column, value in enumerate(rows[index]):
            if not isinstance(value, str):
                continue
            normalized = re.sub(r'[^A-Z0-9]', '', _normalized_text(value))
            if normalized.startswith('1014ANOS'):
                age_headers.setdefault('10 - 14 años', column)
            elif normalized.startswith('1519ANOS'):
                age_headers.setdefault('15 - 19 años', column)
    if len(age_headers) != 2:
        return None

    sex_columns = {}
    for index in range(header_index, min(header_index + 4, section_end)):
        for column, value in enumerate(rows[index]):
            sex = _sex_label(value)
            if sex and any(abs(column - age_column) <= 2 for age_column in age_headers.values()):
                for age, age_column in age_headers.items():
                    if abs(column - age_column) <= 2:
                        sex_columns.setdefault(age, {})[sex] = column
    if any(set(columns) != {'masculino', 'femenino'} for columns in sex_columns.values()):
        return None

    total_row_index = next(
        (
            index for index in range(header_index + 1, section_end)
            if rows[index] and isinstance(rows[index][0], str)
            and _normalized_text(rows[index][0]) == 'TOTAL'
        ),
        None,
    )
    if total_row_index is None:
        return None
    total_row = rows[total_row_index]

    lugares_control = []
    for row in rows[header_index + 1:total_row_index]:
        if not row or not isinstance(row[0], str):
            continue
        nombre_lugar = row[0].strip()
        if not _normalized_text(nombre_lugar).startswith('EN '):
            continue

        filas_lugar = []
        for age in ('10 - 14 años', '15 - 19 años'):
            columns = sex_columns[age]
            total_column = age_headers[age]
            total = _number(row[total_column]) if total_column < len(row) else None
            male = _number(row[columns['masculino']]) if columns['masculino'] < len(row) else None
            female = _number(row[columns['femenino']]) if columns['femenino'] < len(row) else None
            if all(value is None for value in (total, male, female)):
                continue
            filas_lugar.append({
                'rango_etario': age,
                'total_rango': _format_number(total) if total is not None else '0',
                'masculino_rango': _format_number(male) if male is not None else None,
                'femenino_rango': _format_number(female) if female is not None else None,
            })
        if filas_lugar:
            lugares_control.append({
                'nombre': nombre_lugar,
                'filas': filas_lugar,
            })

    additional_columns = []
    for key, label, markers in (
        ('pueblos_originarios', 'Pueblos originarios', ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')),
        ('migrantes', 'Migrantes', ('MIGRANTE', 'MIGRANTES')),
        ('sename', 'SENAME', ('SENAME/',)),
        ('mejor_ninez', 'Mejor Niñez', ('SERVICIO NACIONAL PROTECCION ESPECIALIZADA',)),
    ):
        column = next(
            (
                column for index in range(header_index, min(header_index + 3, section_end))
                for column, value in enumerate(rows[index])
                if isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in markers)
            ),
            None,
        )
        if column is not None:
            additional_columns.append({'key': key, 'label': label, 'column': column})
    additional_columns.sort(key=lambda column: column['column'])

    control_type = 'Control de salud integral de adolescentes'
    table_rows = []
    for age in ('10 - 14 años', '15 - 19 años'):
        columns = sex_columns[age]
        male = _number(total_row[columns['masculino']]) if columns['masculino'] < len(total_row) else None
        female = _number(total_row[columns['femenino']]) if columns['femenino'] < len(total_row) else None
        combined = sum((value for value in (male, female) if value is not None), Decimal('0'))
        table_rows.append({
            'tipo_control': control_type,
            'profesional': 'Total',
            'total': _format_number(combined),
            'rango_etario': age,
            'total_rango': _format_number(combined),
            'tiene_desglose_sexo_etario': True,
            'masculino_rango': _format_number(male) if male is not None else None,
            'femenino_rango': _format_number(female) if female is not None else None,
            'masculino_total': None,
            'femenino_total': None,
        })

    additional_row = {
        'tipo_control': control_type,
        'profesional': 'Total',
        'valores_columnas': [],
    }
    for column in additional_columns:
        value = _number(total_row[column['column']]) if column['column'] < len(total_row) else None
        display_value = _format_number(value) if value is not None else '0'
        additional_row[column['key']] = display_value
        additional_row['valores_columnas'].append(display_value)

    for lugar in lugares_control:
        lugar['adicionales'] = {}
        for column in additional_columns:
            lugar_row = next(
                (
                    row for row in rows[header_index + 1:total_row_index]
                    if row and isinstance(row[0], str)
                    and row[0].strip() == lugar['nombre']
                ),
                None,
            )
            value = (
                _number(lugar_row[column['column']])
                if lugar_row and column['column'] < len(lugar_row)
                else None
            )
            lugar['adicionales'][column['key']] = (
                _format_number(value) if value is not None else '0'
            )

    total_control = {
        'nombre': 'TOTAL',
        'rangos': {},
        'adicionales': {},
    }
    for age in ('10 - 14 años', '15 - 19 años'):
        columns = sex_columns[age]
        total_control['rangos'][age] = {
            'ambos': _format_number(
                _number(total_row[age_headers[age]]) if age_headers[age] < len(total_row) else None
            ) if age_headers[age] < len(total_row) and _number(total_row[age_headers[age]]) is not None else '0',
            'masculino': _format_number(
                _number(total_row[columns['masculino']]) if columns['masculino'] < len(total_row) else None
            ) if columns['masculino'] < len(total_row) and _number(total_row[columns['masculino']]) is not None else '0',
            'femenino': _format_number(
                _number(total_row[columns['femenino']]) if columns['femenino'] < len(total_row) else None
            ) if columns['femenino'] < len(total_row) and _number(total_row[columns['femenino']]) is not None else '0',
        }
    for column in additional_columns:
        value = _number(total_row[column['column']]) if column['column'] < len(total_row) else None
        total_control['adicionales'][column['key']] = (
            _format_number(value) if value is not None else '0'
        )

    return {
        'titulo': 'Lugar del control, según edad',
        'filas': table_rows,
        'lugares_control': lugares_control,
        'total_control': total_control,
        'mostrar_tabla_etaria': False,
        'desglose_demografico': [],
        'columnas_adicionales': [
            {'key': column['key'], 'label': column['label']}
            for column in additional_columns
        ],
        'filas_adicionales': [additional_row],
    }


def _section_e_table(rows, section_index, section_end):
    header_index = next(
        (
            index for index in range(section_index + 1, section_end)
            if rows[index] and _normalized_text(rows[index][0]) == 'CURSO'
        ),
        None,
    )
    if header_index is None or header_index + 1 >= section_end:
        return None

    header_row = rows[header_index]
    columns = [
        {'key': 'casos_gestionados', 'label': 'Total casos gestionados', 'column': 4},
        {'key': 'casos_pesquisados_riesgo', 'label': 'Casos pesquisados con riesgo', 'column': 5},
        {'key': 'diagnostico_participativo', 'label': 'Diagnóstico participativo', 'column': 6},
        {'key': 'problematicas_intervenidas', 'label': 'Número de problemáticas intervenidas', 'column': 7},
        {'key': 'intervenciones_educativas_finalizadas', 'label': 'Intervenciones educativas finalizadas', 'column': 8},
    ]
    demographic_columns = [
        {'key': 'pueblos_originarios', 'label': 'Pueblos originarios', 'column': 9},
        {'key': 'migrantes', 'label': 'Migrantes', 'column': 10},
        {'key': 'sename', 'label': 'SENAME', 'column': 11},
        {'key': 'mejor_ninez', 'label': 'Mejor Niñez', 'column': 12},
    ]
    total_column = _find_total_column(header_row)
    total_establishments = None
    courses = []
    course_rows = []
    demographic_totals = {
        column['key']: None for column in demographic_columns
    }
    expected_courses = (
        'KINDER',
        'PRIMERO BASICO',
        'SEGUNDO BASICO',
        'TERCERO BASICO',
        'CUARTO BASICO',
    )
    for row in rows[header_index + 2:section_end]:
        if not row or not isinstance(row[0], str) or not row[0].strip():
            continue
        course_name = row[0].strip()
        normalized_name = _normalized_text(course_name)
        if normalized_name.startswith('TOTAL DE ESTABLECIMIENTOS EDUCACIONALES'):
            total_establishments = (
                _number(row[total_column])
                if total_column is not None and total_column < len(row)
                else None
            )
            continue
        if not any(normalized_name.startswith(course) for course in expected_courses):
            continue

        values = {}
        for column in columns:
            value = _number(row[column['column']]) if column['column'] < len(row) else None
            values[column['key']] = _format_number(value) if value is not None else '0'
        for column in demographic_columns:
            value = _number(row[column['column']]) if column['column'] < len(row) else None
            if value is not None:
                current_total = demographic_totals[column['key']]
                demographic_totals[column['key']] = (
                    value if current_total is None else current_total + value
                )
        course = {
            'nombre': course_name,
            'tipo_control': course_name,
            'valores': [values[column['key']] for column in columns],
        }
        courses.append(course)
        total = _number(row[total_column]) if total_column is not None and total_column < len(row) else None
        course_rows.append({
            'tipo_control': course_name,
            'profesional': '',
            'total': _format_number(total) if total is not None else '0',
            'rango_etario': 'Sin desglose etario',
            'total_rango': '0',
            'tiene_desglose_sexo_etario': False,
            'masculino_rango': None,
            'femenino_rango': None,
            'masculino_total': None,
            'femenino_total': None,
        })

    if not courses:
        return None

    return {
        'titulo': 'Controles individuales de salud en establecimientos educacionales',
        'filas': course_rows,
        'cursos': courses,
        'columnas_curso': [
            {'key': column['key'], 'label': column['label']}
            for column in columns
        ],
        'columnas_demograficas': [
            {'key': column['key'], 'label': column['label']}
            for column in demographic_columns
        ],
        'valores_demograficos': [
            (
                _format_number(demographic_totals[column['key']])
                if demographic_totals[column['key']] is not None else '0'
            )
            for column in demographic_columns
        ],
        'total_establecimientos': (
            _format_number(total_establishments)
            if total_establishments is not None else '0'
        ),
        'es_seccion_e': True,
        'mostrar_tabla_etaria': False,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
    }


def _section_g_table(rows, section_index, section_end):
    header_index = next(
        (
            index for index in range(section_index + 1, section_end)
            if rows[index]
            and isinstance(rows[index][0], str)
            and _normalized_text(rows[index][0]).startswith('RANGO ETARIO')
        ),
        None,
    )
    if header_index is None:
        return None

    column_definitions = [
        ('total', 'TOTAL', ('TOTAL',)),
        ('normales', 'Normales', ('NORMALES',)),
        ('inadecuados', 'Inadecuados', ('INADECUADOS',)),
        ('atipicos', 'Atípicos', ('ATIPICOS',)),
        ('hpv', 'Positivo (HPV)', ('HPV',)),
        ('nie_i', 'Positivo (NIE I)', ('NIE I',)),
        ('nie_ii', 'Positivo (NIE II)', ('NIE II',)),
        ('nie_iii', 'Positivo (NIE III)', ('NIE III',)),
        ('epidermoide', 'Positivo (Epidermoide)', ('EPIDERMOIDE',)),
        ('adenocarcinoma', 'Positivo (Adenocarcinoma)', ('ADENOCARCINOMA',)),
        (
            'trans_masculino',
            "Total PAP's informados en trans masculino",
            ('TOTAL PAP INFORMADOS EN TRANS MASCULINO',),
        ),
    ]
    columns = {}
    for row in rows[header_index:header_index + 4]:
        for column_index, value in enumerate(row):
            if not isinstance(value, str):
                continue
            normalized = re.sub(r'\s+', ' ', _normalized_text(value))
            for key, _, markers in column_definitions:
                if key in columns:
                    continue
                if key == 'total':
                    if normalized == 'TOTAL':
                        columns[key] = column_index
                    continue
                exact_match = key in {
                    'normales',
                    'inadecuados',
                    'atipicos',
                    'hpv',
                    'nie_i',
                    'nie_ii',
                    'nie_iii',
                }
                if any(
                    normalized == marker if exact_match else marker in normalized
                    for marker in markers
                ):
                    columns[key] = column_index

    if len(columns) != len(column_definitions):
        return None

    data_rows = []
    total_values = None
    for row in rows[header_index + 1:section_end]:
        if not row or not isinstance(row[0], str):
            continue
        age_label = row[0].strip()
        normalized_age = _normalized_text(age_label)
        if normalized_age == 'TOTAL':
            total_values = {
                key: (
                    _format_number(_number(row[column_index]))
                    if column_index < len(row) and _number(row[column_index]) is not None
                    else '0'
                )
                for key, column_index in columns.items()
            }
            continue
        if not _es_etiqueta_edad(age_label):
            continue

        values = {
            key: (
                _format_number(_number(row[column_index]))
                if column_index < len(row) and _number(row[column_index]) is not None
                else '0'
            )
            for key, column_index in columns.items()
        }
        data_rows.append({
            'tipo_control': 'Resultados PAP por rango etario',
            'profesional': '',
            'total': '0',
            'rango_etario': age_label,
            'total_rango': '0',
            'valores': [values[key] for key, _, _ in column_definitions],
        })

    if not data_rows:
        return None

    if total_values is None:
        total_values = {key: '0' for key, _, _ in column_definitions}

    section_title = _normalized_text(rows[section_index][0])
    table_title = (
        'Resultados de PAP informados por rango etario'
        if section_title.startswith(('SECCION G.1 ', 'SECCION G.2 '))
        else 'PAP tomados e informados según resultado'
    )
    return {
        'titulo': table_title,
        'filas': data_rows,
        'columnas_g': [
            {'key': key, 'label': label}
            for key, label, _ in column_definitions
        ],
        'totales_g': [total_values[key] for key, _, _ in column_definitions],
        'es_seccion_g': True,
        'mostrar_tabla_etaria': False,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
    }


def _section_h_table(rows, section_index, section_end, subsection='H'):
    header_index = next(
        (
            index for index in range(section_index + 1, section_end)
            if rows[index]
            and isinstance(rows[index][0], str)
            and _normalized_text(rows[index][0]).startswith('RANGO ETARIO')
        ),
        None,
    )
    if header_index is None:
        return None

    if subsection == 'H':
        conventional_columns = [
            ('vph_convencional_negativo', 'VPH (-)', 2),
            ('vph_convencional_16', 'VPH 16 (+)', 3),
            ('vph_convencional_18', 'VPH 18 (+)', 4),
            ('vph_convencional_ar', 'VPH AR* (+)', 5),
        ]
        autotoma_columns = [
            ('vph_autotoma_negativo', 'VPH (-)', 8),
            ('vph_autotoma_16', 'VPH 16 (+)', 9),
            ('vph_autotoma_18', 'VPH 18 (+)', 10),
            ('vph_autotoma_ar', 'VPH AR* (+)', 11),
        ]
        column_groups = [
            ('Total examen VPH convencional', [
                ('total_vph_convencional', 'Total examen VPH convencional', 1),
            ]),
            ('Resultados de VPH convencional informados', conventional_columns),
            ('VPH informado en trans masculino', [
                ('vph_convencional_trans', 'VPH informado en trans masculino', 6),
            ]),
            ('Total Examen Autotoma de VPH', [
                ('total_vph_autotoma', 'Total Examen Autotoma de VPH', 7),
            ]),
            ('Resultados de autotoma de VPH informados', autotoma_columns),
            ('VPH autotoma en trans masculino informados', [
                ('vph_autotoma_trans', 'VPH autotoma en trans masculino informados', 12),
            ]),
            ('Total exámenes tamizaje priorizado', [
                ('tamizaje_priorizado', 'Total exámenes tamizaje priorizado', 13),
            ]),
        ]
        additional_columns = []
        title = 'VPH convencional y autotoma según rango etario'
    else:
        result_columns = [
            ('vph_informado_negativo', 'VPH (-)', 2),
            ('vph_informado_16', 'VPH 16 (+)', 3),
            ('vph_informado_18', 'VPH 18 (+)', 4),
            ('vph_informado_ar', 'VPH AR* (+)', 5),
        ]
        column_groups = [
            ('Total de exámenes procesados', [
                ('examenes_procesados', 'Total de exámenes procesados', 1),
            ]),
            ('Resultados de VPH informados', result_columns),
            ('VPH informados en trans masculino', [
                ('vph_informado_trans', 'VPH informados en trans masculino', 6),
            ]),
            ('Examen VPH autotoma informado', [
                ('vph_autotoma_informado', 'Examen VPH autotoma informado', 7),
            ]),
            ('Exámenes tamizaje priorizado', [
                ('tamizaje_priorizado', 'Exámenes tamizaje priorizado', 8),
            ]),
        ]
        additional_columns = []
        title = 'VPH informados según rango etario'

    column_definitions = [
        column for _, group_columns in column_groups for column in group_columns
    ] + additional_columns

    def value_at(row, column):
        value = _number(row[column]) if column < len(row) else None
        return value

    data_rows = []
    total_values = None
    for row in rows[header_index + 1:section_end]:
        if not row or not isinstance(row[0], str):
            continue
        age_label = row[0].strip()
        if _normalized_text(age_label) == 'TOTAL':
            total_values = {
                key: _format_number(value_at(row, column))
                if value_at(row, column) is not None else '0'
                for key, _, column in column_definitions
            }
            continue
        if not _es_etiqueta_edad(age_label):
            continue

        values = [
            _format_number(value_at(row, column))
            if value_at(row, column) is not None else '0'
            for key, _, column in column_definitions
        ]
        data_rows.append({
            'tipo_control': 'Resultados VPH por rango etario',
            'profesional': '',
            'total': '0',
            'rango_etario': age_label,
            'total_rango': '0',
            'valores': values,
        })

    if not data_rows:
        return None

    if total_values is None:
        total_values = {key: '0' for key, _, _ in column_definitions}

    serialized_columns = [
        {'key': key, 'label': label}
        for key, label, _ in column_definitions
    ]
    serialized_groups = []
    column_offset = 0
    for label, group_columns in column_groups:
        serialized_groups.append({
            'label': label,
            'mostrar_subcolumnas': len(group_columns) > 1,
            'columnas': serialized_columns[
                column_offset:column_offset + len(group_columns)
            ],
        })
        column_offset += len(group_columns)
    return {
        'titulo': title,
        'filas': data_rows,
        'columnas_h': serialized_columns,
        'grupos_columnas_h': serialized_groups,
        'columnas_h_adicionales': serialized_columns[column_offset:],
        'totales_h': [total_values[key] for key, _, _ in column_definitions],
        'es_seccion_h': True,
        'mostrar_tabla_etaria': False,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
    }


def _is_subheader(row, total_column):
    total = _number(row[total_column]) if total_column < len(row) else None
    if total is not None:
        return False
    values = {_normalized_text(value) for value in row if isinstance(value, str) and value.strip()}
    return bool(values) and values.issubset({'HOMBRES', 'MUJERES', 'AMBOS SEXOS'})


def _reemplazar_tabla_a09_i(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION I')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION I')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('Menor o igual a 2 años', 6),
        ('3 años', 8),
        ('4 años', 10),
        ('5 años', 12),
        ('6 años', 14),
        ('7 años', 16),
        ('8-9 años', 18),
        ('10-14 años', 20),
        ('15-19 años', 22),
        ('20-24 años', 24),
        ('25-34 años', 26),
        ('35-44 años', 28),
        ('45-59 años', 30),
        ('60-64 años', 32),
        ('65-74 años', 34),
        ('75 y más años', 36),
    ]

    def datos(row):
        return {
            'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
                if column + 1 < len(row)
            ],
            'gestantes': _zero_or_format(row[38]) if 38 < len(row) else '0',
            'sesenta_anos': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'pertinencia_referencia': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'pertinencia_clinica': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'inasistente': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'compra_servicio': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'ortodoncia_interceptiva': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'usuarios_discapacidad': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'usuarios_oncologicos': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'contrarreferencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'migrantes': _zero_or_format(row[48]) if 48 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[49]) if 49 < len(row) else '0',
        }

    grupos = []
    consultas = {'especialidad': 'Consultas', 'tipos': []}
    grupo_actual = None
    for row in rows[inicio + 4:fin]:
        especialidad = _texto_celda(row, 0)
        tipo = _texto_celda(row, 1)
        if especialidad:
            if especialidad.startswith('TOTAL'):
                break
            if especialidad == 'Consultas':
                consultas['tipos'].append({
                    'tipo': tipo,
                    **datos(row),
                })
                continue
            grupo_actual = {'especialidad': especialidad, 'tipos': []}
            grupos.append(grupo_actual)
            if tipo:
                grupo_actual['tipos'].append({'tipo': tipo, **datos(row)})
        elif tipo and grupo_actual is not None:
            grupo_actual['tipos'].append({'tipo': tipo, **datos(row)})
        elif tipo and especialidad == '':
            consultas['tipos'].append({'tipo': tipo, **datos(row)})
    seccion['tablas'] = [{
        'titulo': 'Consultas, ingresos y egresos en especialidades',
        'filas': [],
        'consultas_a09_i': consultas,
        'especialidades_a09_i': grupos,
        'es_seccion_a09_i': True,
    }]


def _reemplazar_tabla_a09_h(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION H')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION H')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 4:fin]:
        actividad = _texto_celda(row, 0)
        if not actividad:
            continue
        filas.append({
            'actividad': actividad,
            'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'procedimiento': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'cirugia_menor': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'cirugia_mayor_no_ambulatoria': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'cirugia_mayor_ambulatoria': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'usuarios_discapacidad': _zero_or_format(row[10]) if 10 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Sedación y anestesia',
        'filas': [],
        'filas_a09_h': filas,
        'es_seccion_a09_h': True,
    }]


def _reemplazar_tabla_a09_g(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION G')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION G')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('Menos de 1 año', 6),
        ('1 año', 8),
        ('2 años', 10),
        ('3 años', 12),
        ('4 años', 14),
        ('5 años', 16),
        ('6 años', 18),
        ('7 años', 20),
        ('8-9 años', 22),
        ('10-14 años', 24),
        ('15-19 años', 26),
        ('20-29 años', 28),
        ('30-39 años', 30),
        ('40-49 años', 32),
        ('50-59 años', 34),
        ('60-64 años', 36),
        ('65-74 años', 38),
        ('75 y más años', 40),
    ]

    def datos(row):
        return {
            'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'compra_servicio': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'usuarios_discapacidad': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'sename': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'proteccion_ninez': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'migrantes': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'egreso_abandono': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'ingreso_integral_cronica': _zero_or_format(row[48]) if 48 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[49]) if 49 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
                if column + 1 < len(row)
            ],
        }

    grupos = [{'programa': 'Actividades generales', 'actividades': []}]
    grupo_actual = grupos[0]
    actividad_actual = None
    for row in rows[inicio + 4:fin]:
        programa = _texto_celda(row, 0)
        actividad = _texto_celda(row, 1)
        detalle = _texto_celda(row, 2)
        if programa:
            grupo_actual = next(
                (grupo for grupo in grupos if grupo['programa'] == programa),
                None,
            )
            if grupo_actual is None:
                grupo_actual = {'programa': programa, 'actividades': []}
                grupos.append(grupo_actual)
            actividad_actual = None
        if actividad:
            actividad_actual = next(
                (item for item in grupo_actual['actividades'] if item['actividad'] == actividad),
                None,
            )
            if actividad_actual is None:
                actividad_actual = {'actividad': actividad, 'medidas': [], 'datos': datos(row)}
                grupo_actual['actividades'].append(actividad_actual)
            if detalle:
                medida = next(
                    (item for item in actividad_actual['medidas'] if item['medida'] == detalle),
                    None,
                )
                if medida is None:
                    actividad_actual['medidas'].append({'medida': detalle, **datos(row)})
        elif programa and not actividad and not detalle:
            actividad_actual = next(
                (item for item in grupo_actual['actividades'] if item['actividad'] == programa),
                None,
            )
            if actividad_actual is None:
                actividad_actual = {'actividad': programa, 'medidas': [], 'datos': datos(row)}
                grupo_actual['actividades'].append(actividad_actual)
        elif detalle and actividad_actual is not None:
            medida = next(
                (item for item in actividad_actual['medidas'] if item['medida'] == detalle),
                None,
            )
            if medida is None:
                actividad_actual['medidas'].append({'medida': detalle, **datos(row)})
        elif not actividad and not detalle and programa is None:
            continue

    for grupo in grupos:
        for actividad in grupo['actividades']:
            actividad['rowspan'] = len(actividad['medidas']) if actividad['medidas'] else 1
        grupo['rowspan'] = sum(actividad['rowspan'] for actividad in grupo['actividades'])
    seccion['tablas'] = [{
        'titulo': 'Estrategias de salud bucal',
        'filas': [],
        'grupos_a09_g': grupos,
        'es_seccion_a09_g': True,
    }]


def _reemplazar_tabla_a09_f1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION F.1')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 4:fin]:
        especialidad = _texto_celda(row, 0)
        if not especialidad:
            continue
        filas.append({
            'especialidad': especialidad,
            'total_cirugia_menor': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'menor_sala': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'menor_quirofano_menor': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'menor_quirofano_mayor': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'implantes': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'tercer_molar': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'discapacidad_menor': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'total_cirugia_mayor': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'mayor_ambulatoria': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'mayor_no_ambulatoria': _zero_or_format(row[10]) if 10 < len(row) else '0',
            'implantes_mayor': _zero_or_format(row[11]) if 11 < len(row) else '0',
            'tercer_molar_mayor': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'discapacidad_mayor': _zero_or_format(row[13]) if 13 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Actividades quirúrgicas por especialidad',
        'filas': [],
        'filas_a09_f1': filas,
        'es_seccion_a09_f1': True,
    }]


def _reemplazar_tabla_a09_f(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION F')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('Menos de 1 año - 1 año', 6),
        ('2 años', 8),
        ('3 años', 10),
        ('4 años', 12),
        ('5 años', 14),
        ('6 años', 16),
        ('7 años', 18),
        ('8-9 años', 20),
        ('10-14 años', 22),
        ('15-19 años', 24),
        ('20-29 años', 26),
        ('30-39 años', 28),
        ('40-49 años', 30),
        ('50-59 años', 32),
        ('60-64 años', 34),
        ('65-74 años', 36),
        ('75 y más años', 38),
    ]
    grupos = [
        {'padre': 'Respuesta a interconsulta personas hospitalizadas', 'filas': []},
        {'padre': 'Visita a sala', 'filas': []},
    ]
    independientes = []
    padre_actual = ''
    for row in rows[inicio + 4:fin]:
        actividad = _texto_celda(row, 0)
        especialidad = _texto_celda(row, 1)
        if actividad:
            padre_actual = actividad
        fila = None
        if especialidad:
            fila = {
                'especialidad': especialidad,
                'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
                'rangos': [
                    {
                        'rango_etario': label,
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for label, column in rangos
                ],
                'doce_anos': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'gestantes': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'sedacion_inhalatoria': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'sesenta_anos': _zero_or_format(row[43]) if 43 < len(row) else '0',
            }
            grupo = next((g for g in grupos if padre_actual.startswith(g['padre'])), None)
            if grupo is not None:
                grupo['filas'].append(fila)
            continue
        if actividad:
            independientes.append({
                'actividad': actividad,
                'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
                'rangos': [
                    {
                        'rango_etario': label,
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for label, column in rangos
                ],
                'doce_anos': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'gestantes': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'sedacion_inhalatoria': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'sesenta_anos': _zero_or_format(row[43]) if 43 < len(row) else '0',
            })
    seccion['tablas'] = [{
        'titulo': 'Actividades de especialidades',
        'filas': [],
        'grupos_a09_f': grupos,
        'independientes_a09_f': independientes,
        'es_seccion_a09_f': True,
    }]


def _reemplazar_tabla_a09_c(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION C')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('Menos de 1 año', 6),
        ('1 año', 8),
        ('2 años', 10),
        ('3 años', 12),
        ('4 años', 14),
        ('5 años', 16),
        ('6 años', 18),
        ('7 años', 20),
        ('8-9 años', 22),
        ('10-14 años', 24),
        ('15-19 años', 26),
        ('20-29 años', 28),
        ('30-39 años', 30),
        ('40-49 años', 32),
        ('50-59 años', 34),
        ('60-64 años', 36),
        ('65-74 años', 38),
    ]

    ingresos = []
    for row in rows[inicio + 4:fin]:
        tipo = _texto_celda(row, 0)
        if not tipo or _normalized_text(tipo) == 'TOTAL':
            continue
        if tipo.startswith('Índice') or tipo.startswith('N° de dientes') or tipo.startswith('Código'):
            break
        ingresos.append({
            'tipo': tipo,
            'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })

    def leer_bloque(titulo, inicio_fila, fin_fila, niveles):
        titulo_normalizado = _normalized_text(titulo)
        filas = []
        for row in rows[inicio_fila:fin_fila]:
            nivel = _texto_celda(row, 2)
            if nivel:
                filas.append({
                    'nivel': nivel,
                    'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'hombres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'mujeres': _zero_or_format(row[5]) if 5 < len(row) else '0',
                    'rangos': [
                        {
                            'rango_etario': label,
                            'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                            'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                        }
                        for label, column in rangos
                    ],
                })
        return {
            'titulo': titulo,
            'total': niveles.get('total', '0'),
            'hombres': niveles.get('hombres', '0'),
            'mujeres': niveles.get('mujeres', '0'),
            'niveles': filas,
        }

    ceod_inicio = next((i for i in range(inicio, fin) if 'INDICE CEOD' in _normalized_text(_texto_celda(rows[i], 0))), None)
    ceod_fin = (
        next((i for i in range(ceod_inicio + 1, fin) if _normalized_text(_texto_celda(rows[i], 0)) == 'TOTAL'), ceod_inicio + 1)
        if ceod_inicio is not None else inicio
    )
    ceod_row = rows[ceod_inicio] if ceod_inicio is not None else []
    ceod = leer_bloque(
        'Índice CEOD o COPD',
        ceod_inicio + 1 if ceod_inicio is not None else inicio,
        ceod_fin,
        {
            'total': _zero_or_format(ceod_row[3]) if ceod_inicio is not None and 3 < len(ceod_row) else '0',
            'hombres': _zero_or_format(ceod_row[4]) if ceod_inicio is not None and 4 < len(ceod_row) else '0',
            'mujeres': _zero_or_format(ceod_row[5]) if ceod_inicio is not None and 5 < len(ceod_row) else '0',
        },
    )
    ceod['niveles'].insert(0, {
        'nivel': '0',
        'total': ceod['total'],
        'hombres': ceod['hombres'],
        'mujeres': ceod['mujeres'],
        'rangos': [
            {
                'rango_etario': label,
                'hombres': _zero_or_format(ceod_row[column]) if ceod_inicio is not None and column < len(ceod_row) else '0',
                'mujeres': _zero_or_format(ceod_row[column + 1]) if ceod_inicio is not None and column + 1 < len(ceod_row) else '0',
            }
            for label, column in rangos
        ],
    })
    ceod_total_row = rows[ceod_fin] if ceod_fin < len(rows) else []
    ceod['total_fila'] = {
        'nivel': 'TOTAL',
        'total': _zero_or_format(ceod_total_row[3]) if 3 < len(ceod_total_row) else '0',
        'hombres': _zero_or_format(ceod_total_row[4]) if 4 < len(ceod_total_row) else '0',
        'mujeres': _zero_or_format(ceod_total_row[5]) if 5 < len(ceod_total_row) else '0',
        'rangos': [
            {
                'hombres': _zero_or_format(ceod_total_row[column]) if column < len(ceod_total_row) else '0',
                'mujeres': _zero_or_format(ceod_total_row[column + 1]) if column + 1 < len(ceod_total_row) else '0',
            }
            for _, column in rangos
        ],
    }
    ceod['rowspan'] = len(ceod['niveles']) + 1

    dientes_inicio = next((i for i in range(inicio, fin) if 'DIENTES' in _normalized_text(_texto_celda(rows[i], 0))), None)
    dientes_fin = (
        next((i for i in range(dientes_inicio + 1, fin) if _normalized_text(_texto_celda(rows[i], 0)) == 'TOTAL'), dientes_inicio + 1)
        if dientes_inicio is not None else inicio
    )
    dientes_row = rows[dientes_inicio] if dientes_inicio is not None else []
    dientes = leer_bloque(
        'N° de dientes',
        dientes_inicio + 1 if dientes_inicio is not None else inicio,
        dientes_fin,
        {
            'total': _zero_or_format(dientes_row[3]) if dientes_inicio is not None and 3 < len(dientes_row) else '0',
            'hombres': _zero_or_format(dientes_row[4]) if dientes_inicio is not None and 4 < len(dientes_row) else '0',
            'mujeres': _zero_or_format(dientes_row[5]) if dientes_inicio is not None and 5 < len(dientes_row) else '0',
        },
    )
    dientes_total_row = rows[dientes_fin] if dientes_fin < len(rows) else []
    dientes['total_fila'] = {
        'nivel': 'TOTAL',
        'total': _zero_or_format(dientes_total_row[3]) if 3 < len(dientes_total_row) else '0',
        'hombres': _zero_or_format(dientes_total_row[4]) if 4 < len(dientes_total_row) else '0',
        'mujeres': _zero_or_format(dientes_total_row[5]) if 5 < len(dientes_total_row) else '0',
        'rangos': [
            {
                'hombres': _zero_or_format(dientes_total_row[column]) if column < len(dientes_total_row) else '0',
                'mujeres': _zero_or_format(dientes_total_row[column + 1]) if column + 1 < len(dientes_total_row) else '0',
            }
            for _, column in rangos
        ],
    }
    dientes['rowspan'] = len(dientes['niveles']) + 1

    epb_inicio = next((i for i in range(inicio, fin) if 'CODIGO EXAMEN PERIODONTAL BASICO' in _normalized_text(_texto_celda(rows[i], 0))), None)
    epb_fin = (
        next((i for i in range(epb_inicio + 1, fin) if _normalized_text(_texto_celda(rows[i], 0)) == 'TOTAL'), epb_inicio + 1)
        if epb_inicio is not None else inicio
    )
    epb_row = rows[epb_inicio] if epb_inicio is not None else []
    epb = leer_bloque(
        'Código examen periodontal básico (EPB)',
        epb_inicio + 1 if epb_inicio is not None else inicio,
        epb_fin,
        {
            'total': _zero_or_format(epb_row[3]) if epb_inicio is not None and 3 < len(epb_row) else '0',
            'hombres': _zero_or_format(epb_row[4]) if epb_inicio is not None and 4 < len(epb_row) else '0',
            'mujeres': _zero_or_format(epb_row[5]) if epb_inicio is not None and 5 < len(epb_row) else '0',
        },
    )
    epb_total_row = rows[epb_fin] if epb_fin < len(rows) else []
    epb['total_fila'] = {
        'nivel': 'TOTAL',
        'total': _zero_or_format(epb_total_row[3]) if 3 < len(epb_total_row) else '0',
        'hombres': _zero_or_format(epb_total_row[4]) if 4 < len(epb_total_row) else '0',
        'mujeres': _zero_or_format(epb_total_row[5]) if 5 < len(epb_total_row) else '0',
        'rangos': [
            {
                'hombres': _zero_or_format(epb_total_row[column]) if column < len(epb_total_row) else '0',
                'mujeres': _zero_or_format(epb_total_row[column + 1]) if column + 1 < len(epb_total_row) else '0',
            }
            for _, column in rangos
        ],
    }
    epb['rowspan'] = len(epb['niveles']) + 1

    seccion['tablas'] = [{
        'titulo': 'Ingresos y egresos de odontología',
        'filas': [],
        'filas_a09_c': ingresos,
        'ceod_a09_c': ceod,
        'dientes_a09_c': dientes,
        'epb_a09_c': epb,
        'bloques_a09_c': [ceod, dientes, epb],
        'es_seccion_a09_c': True,
    }]


def _reemplazar_tabla_a11_f(sections, rows):
    """Construye la Sección F de REM-A11 con instancia (rowspan) y subcategorías."""
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION F')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    header_index = next(
        (index for index in range(inicio + 1, fin)
         if _find_total_column(rows[index]) is not None),
        None,
    )
    if header_index is None or header_index + 2 >= fin:
        return
    header_row = rows[header_index]
    age_row = rows[header_index + 1]
    sub_row = rows[header_index + 2]
    total_col = _find_total_column(header_row)
    if total_col < 2:
        return

    max_col = max(len(header_row), len(age_row), len(sub_row))
    pares = []
    col = total_col
    while col + 1 < max_col:
        sub_a = _texto_celda(sub_row, col)
        sub_b = _texto_celda(sub_row, col + 1)
        if not sub_a and not sub_b:
            break
        pares.append((
            col,
            _texto_celda(header_row, col),
            _texto_celda(age_row, col),
            sub_a or 'Procesados',
            sub_b or 'Confirmados positivos por ISP',
        ))
        col += 2
    if not pares:
        return

    grupos_brutos = []
    for _, top_raw, mid_raw, _, _ in pares:
        if top_raw or not grupos_brutos:
            grupos_brutos.append({
                'nombre': top_raw or 'Otros datos',
                'subetiquetas': [mid_raw],
            })
        else:
            grupos_brutos[-1]['subetiquetas'].append(mid_raw)

    grupos_superiores = []
    subgrupos = []
    for grupo in grupos_brutos:
        tiene_sub = any(grupo['subetiquetas'])
        grupos_superiores.append({
            'nombre': grupo['nombre'],
            'colspan': 2 * len(grupo['subetiquetas']),
            'rowspan': 1 if tiene_sub else 2,
        })
        if tiene_sub:
            for sub in grupo['subetiquetas']:
                subgrupos.append({'nombre': sub, 'colspan': 2})

    grupos = []
    grupos_por_padre = {}
    independientes = []
    padre_actual = ''
    for row in rows[header_index + 3:fin]:
        if _is_subheader(row, total_col):
            continue
        padre = _texto_celda(row, 0)
        subcategoria = _texto_celda(row, 1)
        if padre:
            if _normalized_text(padre).startswith('TOTAL') and not subcategoria:
                continue
            padre_actual = padre
        if not padre and not subcategoria:
            continue
        valores = [
            (
                _zero_or_format(row[c]) if c < len(row) else '0',
                _zero_or_format(row[c + 1]) if c + 1 < len(row) else '0',
            )
            for c, _, _, _, _ in pares
        ]
        if subcategoria:
            nombre_padre = padre_actual or 'Sin instancia'
            if nombre_padre not in grupos_por_padre:
                grupo = {'padre': nombre_padre, 'filas': []}
                grupos_por_padre[nombre_padre] = grupo
                grupos.append(grupo)
            grupos_por_padre[nombre_padre]['filas'].append({
                'subcategoria': subcategoria,
                'valores': valores,
            })
        else:
            independientes.append({
                'actividad': padre,
                'valores': valores,
            })

    if not grupos and not independientes:
        return
    seccion['tablas'] = [{
        'titulo': _texto_celda(header_row, 0) or 'GRUPOS DE USUARIOS POR INSTANCIA',
        'filas': [],
        'grupos_superiores_a11_f': grupos_superiores,
        'subgrupos_a11_f': subgrupos,
        'pares_a11_f': [{'col_a': sub_a, 'col_b': sub_b} for _, _, _, sub_a, sub_b in pares],
        'grupos_a11_f': grupos,
        'independientes_a11_f': independientes,
        'es_seccion_a11_f': True,
    }]


def parsear_hoja_rem(hoja, rango_etario=''):
    rows = list(hoja.iter_rows(values_only=True))
    title = hoja['A6'].value
    sections = []
    section_lookup = {}
    section_rows = []

    for row_index, row in enumerate(rows):
        first_value = row[0] if row else None
        if _es_titulo_seccion(first_value):
            section_title = str(first_value).strip()
            if section_title not in section_lookup:
                section_lookup[section_title] = {
                    'titulo': section_title,
                    'tablas': [],
                }
                sections.append(section_lookup[section_title])
            section_rows.append(row_index)

    headers = []
    for row_index, row in enumerate(rows):
        if row and isinstance(row[0], str) and _normalized_text(row[0]) == 'CURSO':
            continue
        total_column = _find_total_column(row)
        if total_column is None:
            continue
        has_descriptive_header = any(
            isinstance(value, str) and value.strip()
            for value in row[:total_column]
        )
        if (
            headers
            and headers[-1]['age_row_index'] == row_index
            and not any(
                isinstance(value, str)
                and any(marker in _normalized_text(value) for marker in HEADER_MARKERS)
                for value in row[:total_column]
            )
        ):
            continue
        age_groups, age_row_index = _age_groups(rows, row_index, total_column)
        if not has_descriptive_header and not age_groups:
            continue
        headers.append({
            'row_index': row_index,
            'total_column': total_column,
            'age_groups': age_groups,
            'age_row_index': age_row_index,
        })

    total_sum = Decimal('0')
    total_rows_count = 0
    age_ranges = []
    tipos_control = []

    for header_number, header in enumerate(headers):
        row_index = header['row_index']
        total_column = header['total_column']
        header_row = rows[row_index]
        active_section_title = next(
            (
                str(rows[section_index][0]).strip()
                for section_index in reversed(section_rows)
                if section_index <= row_index
            ),
            '',
        )
        normalized_section = _normalized_text(active_section_title)
        sheet_code = re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or '')))
        if sheet_code == 'A07' and normalized_section.startswith('SECCION A') and (
            'CONSULTAS MEDICAS DE ESPECIALIDAD' in normalized_section
        ):
            continue
        is_section_g = normalized_section.startswith(
            'SECCION G. PROGRAMA DE CANCER DE CUELLO UTERINO: PAP TOMADOS E INFORMADOS'
        ) or normalized_section.startswith(
            'SECCION G.1 PROGRAMA DE CANCER DE CUELLO UTERINO: RESULTADOS DE PAP INFORMADOS'
        ) or normalized_section.startswith(
            'SECCION G.2 PROGRAMA DE CANCER DE CUELLO UTERINO: RESULTADOS DE PAP INFORMADOS'
        )
        is_section_h = normalized_section.startswith(
            'SECCION H. PROGRAMA DE CANCER DE CUELLO UTERINO: VPH TOMADOS E INFORMADOS'
        ) or normalized_section.startswith(
            'SECCION H.1 PROGRAMA DE CANCER DE CUELLO UTERINO:'
        ) or normalized_section.startswith(
            'SECCION H.2 PROGRAMA DE CANCER DE CUELLO UTERINO:'
        )
        if is_section_g or is_section_h:
            continue
        label_header, label_column, professional_column, demographic_columns = _header_details(
            header_row, total_column
        )
        age_groups = header['age_groups']
        age_row_index = header['age_row_index']
        if sheet_code in {'A08', 'A09'}:
            age_groups = [
                group for group in age_groups
                if not any(
                    marker in ' '.join(_normalized_text(group['label']).split())
                    for marker in (
                        'MENOR DE 18', 'MAYOR O IGUAL A 18',
                        '12 ANOS (INCLUIDO', '60 ANOS (INCLUIDO',
                    )
                )
            ]
            age_groups = [
                {**group, 'columns': range(group['columns'].start, group['columns'].start + 2)}
                for group in age_groups
            ]
        if sheet_code == 'A11':
            age_groups = [
                {**group, 'columns': range(group['columns'].start, group['columns'].start + 2)}
                for group in age_groups
            ]
        is_section_a = _normalized_text(active_section_title).startswith(
            'SECCION A: CONTROLES DE SALUD SEXUAL Y REPRODUCTIVA'
        )
        is_section_b = _normalized_text(active_section_title).startswith(
            'SECCION B: CONTROLES DE SALUD SEGUN CICLO VITAL'
        )
        is_section_c = _normalized_text(active_section_title).startswith(
            'SECCION C: CONTROLES SEGUN PROBLEMA DE SALUD'
        )
        is_section_f = _normalized_text(active_section_title).startswith(
            'SECCION F: CONTROLES INTEGRALES DE PERSONAS CON CONDICIONES CRONICAS'
        )
        age_row = rows[age_row_index] if age_row_index is not None else ()
        section_b_columns, section_b_age_columns = (
            _section_b_additional_columns(header_row, age_row)
            if is_section_b else ([], set())
        )
        if section_b_age_columns:
            age_groups = [
                group for group in age_groups
                if group['columns'].start not in section_b_age_columns
            ]
        age_sex_columns, overall_sex_columns = _sex_columns(
            rows,
            age_groups,
            age_row_index,
            row_index,
        )
        is_rem_a04 = (
            'REM-A04' in _normalized_text(str(title or ''))
            or re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A04'
        )
        if age_row_index is not None:
            age_ranges.extend(group['label'] for group in age_groups)

        additional_columns = (
            _section_a_additional_columns(header_row) if is_section_a else []
        )
        if is_rem_a04:
            additional_columns = _section_a04_additional_columns(header_row)
        if is_section_a and not is_rem_a04:
            additional_columns.extend(
                {
                    'key': f'{sex}_total',
                    'label': label,
                    'column': column,
                }
                for sex, label in (
                    ('masculino', 'Masculino'),
                    ('femenino', 'Femenino'),
                )
                if (column := overall_sex_columns.get(sex)) is not None
            )
            additional_columns.sort(key=lambda item: item['column'])
        elif is_section_b:
            additional_columns = section_b_columns + [
                {
                    'key': f'{sex}_total',
                    'label': label,
                    'column': column,
                }
                for sex, label in (
                    ('masculino', 'Masculino'),
                    ('femenino', 'Femenino'),
                )
                if (column := overall_sex_columns.get(sex)) is not None
            ]
            additional_columns.sort(key=lambda item: item['column'])
        elif is_section_c:
            additional_columns = _section_c_additional_columns(
                header_row,
                overall_sex_columns,
            )
        elif is_section_f:
            additional_columns = [
                {'key': 'migrantes', 'label': 'Migrantes', 'column': column}
                for column, value in enumerate(header_row)
                if isinstance(value, str) and 'MIGRANTE' in _normalized_text(value)
            ]
            additional_columns.extend(
                {
                    'key': 'pueblos_originarios',
                    'label': 'Pueblos originarios',
                    'column': column,
                }
                for column, value in enumerate(header_row)
                if isinstance(value, str)
                and any(
                    marker in _normalized_text(value)
                    for marker in ('PUEBLO ORIGINARIO', 'PUEBLOS ORIGINARIOS')
                )
            )
            additional_columns.sort(key=lambda item: item['column'])

        if sheet_code == 'A06' and age_groups:
            last_age_column = max(
                column for group in age_groups for column in group['columns']
            )
            additional_columns = [
                {
                    'key': f'a06_columna_{column}',
                    'label': ' '.join(value.split()),
                    'column': column,
                }
                for column, value in enumerate(header_row)
                if column > last_age_column and isinstance(value, str) and value.strip()
            ]
        if sheet_code in {'A08', 'A09', 'A11', 'A11A', 'A19A', 'A23'} and age_groups:
            additional_columns = _a08_additional_columns(
                header_row,
                age_row,
                rows[age_row_index + 1] if age_row_index is not None and age_row_index + 1 < len(rows) else (),
                age_groups,
            )

        end_index = headers[header_number + 1]['row_index'] if header_number + 1 < len(headers) else len(rows)
        next_section_index = next((index for index in section_rows if index > row_index), None)
        if next_section_index is not None:
            end_index = min(end_index, next_section_index)

        table_rows = []
        demographic_rows = []
        additional_rows = []
        table_detail_sum = Decimal('0')
        table_summary_sum = Decimal('0')
        table_detail_count = 0
        table_total_count = 0
        last_control_type = ''
        data_start = max(row_index + 1, (age_row_index + 1) if age_row_index is not None else row_index + 1)
        for data_index in range(data_start, end_index):
            row = rows[data_index]
            if total_column >= len(row) or _is_subheader(row, total_column):
                continue
            label_value = row[label_column] if label_column < len(row) else None
            professional_value = (
                row[professional_column]
                if professional_column is not None and professional_column < len(row)
                else None
            )
            label_value = str(label_value).strip() if label_value is not None else ''
            professional_value = str(professional_value).strip() if professional_value is not None else ''
            if label_value:
                last_control_type = label_value
            elif professional_value and last_control_type:
                label_value = last_control_type
            if not label_value and not professional_value:
                continue
            if label_value and label_value not in tipos_control:
                tipos_control.append(label_value)
            total = _number(row[total_column])
            age_total_values = [
                _sum_columns(row, group['columns'])
                for group in age_groups
            ]
            if age_groups and age_groups[0]['columns'].start <= total_column:
                total = sum(
                    (value for value in age_total_values if value is not None),
                    Decimal('0'),
                )
            if total is None:
                continue

            originario = _sum_columns(row, demographic_columns['pueblos_originarios'])
            migrantes = _sum_columns(row, demographic_columns['migrantes'])
            if additional_columns:
                additional_row = {
                    'tipo_control': label_value,
                    'profesional': professional_value,
                    'valores_columnas': [],
                }
                for column in additional_columns:
                    value = (
                        _number(row[column['column']])
                        if column['column'] < len(row) else None
                    )
                    value_display = (
                        _format_number(value) if value is not None else '0'
                    )
                    additional_row[column['key']] = value_display
                    additional_row['valores_columnas'].append(value_display)
                additional_rows.append(additional_row)
            if demographic_columns['pueblos_originarios'] or demographic_columns['migrantes']:
                demographic_rows.append({
                    'tipo_control': label_value or '0',
                    'profesional': professional_value,
                    'pueblos_originarios': _format_number(originario) if originario is not None else '0',
                    'migrantes': _format_number(migrantes) if migrantes is not None else '0',
                })
            if age_groups:
                for group_index, (group, age_total) in enumerate(zip(age_groups, age_total_values)):
                    if rango_etario and group['label'] != rango_etario:
                        continue
                    age_sexes = age_sex_columns[group_index]
                    male_range = (
                        _number(row[age_sexes['masculino']])
                        if 'masculino' in age_sexes and age_sexes['masculino'] < len(row)
                        else None
                    )
                    female_range = (
                        _number(row[age_sexes['femenino']])
                        if 'femenino' in age_sexes and age_sexes['femenino'] < len(row)
                        else None
                    )
                    table_rows.append({
                        'tipo_control': label_value or '0',
                        'profesional': professional_value,
                        'total': _format_number(total),
                        'rango_etario': group['label'],
                        'total_rango': _format_number(age_total) if age_total is not None else '0',
                        'tiene_desglose_sexo_etario': bool(age_sexes),
                        'masculino_rango': _format_number(male_range) if male_range is not None else None,
                        'femenino_rango': _format_number(female_range) if female_range is not None else None,
                        'masculino_total': (
                            _format_number(_number(row[overall_sex_columns['masculino']]))
                            if (
                                (is_rem_a04 or (not is_section_a and not is_section_b and not is_section_c))
                                and 'masculino' in overall_sex_columns
                            )
                            and overall_sex_columns['masculino'] < len(row)
                            and _number(row[overall_sex_columns['masculino']]) is not None
                            else None
                        ),
                        'femenino_total': (
                            _format_number(_number(row[overall_sex_columns['femenino']]))
                            if (
                                (is_rem_a04 or (not is_section_a and not is_section_b and not is_section_c))
                                and 'femenino' in overall_sex_columns
                            )
                            and overall_sex_columns['femenino'] < len(row)
                            and _number(row[overall_sex_columns['femenino']]) is not None
                            else None
                        ),
                        'procesados_total': (
                            _format_number(_number(row[total_column]))
                            if sheet_code == 'A11' and _number(row[total_column]) is not None
                            else None
                        ),
                        'reactivos_total': (
                            _format_number(_number(row[total_column + 1]))
                            if sheet_code == 'A11'
                            and total_column + 1 < len(row)
                            and _number(row[total_column + 1]) is not None
                            else None
                        ),
                        'procesados_rango': (
                            _format_number(_number(row[group['columns'].start]))
                            if sheet_code == 'A11'
                            and group['columns'].start < len(row)
                            and _number(row[group['columns'].start]) is not None
                            else None
                        ),
                        'reactivos_rango': (
                            _format_number(_number(row[group['columns'].start + 1]))
                            if sheet_code == 'A11'
                            and group['columns'].start + 1 < len(row)
                            and _number(row[group['columns'].start + 1]) is not None
                            else None
                        ),
                    })
            else:
                table_rows.append({
                    'tipo_control': label_value or '0',
                    'profesional': professional_value,
                    'total': _format_number(total),
                    'rango_etario': 'Sin desglose etario',
                    'total_rango': '0',
                    'tiene_desglose_sexo_etario': False,
                    'masculino_rango': None,
                    'femenino_rango': None,
                    'masculino_total': (
                        _format_number(_number(row[overall_sex_columns['masculino']]))
                        if is_rem_a04
                        and 'masculino' in overall_sex_columns
                        and overall_sex_columns['masculino'] < len(row)
                        and _number(row[overall_sex_columns['masculino']]) is not None
                        else None
                    ),
                    'femenino_total': (
                        _format_number(_number(row[overall_sex_columns['femenino']]))
                        if is_rem_a04
                        and 'femenino' in overall_sex_columns
                        and overall_sex_columns['femenino'] < len(row)
                        and _number(row[overall_sex_columns['femenino']]) is not None
                        else None
                    ),
                })

            total_rows_count += 1
            table_total_count += 1
            if _normalized_text(label_value).startswith('TOTAL') and not professional_value:
                table_summary_sum += total
            else:
                table_detail_sum += total
                table_detail_count += 1

        if table_detail_count:
            total_sum += table_detail_sum
        elif table_total_count:
            total_sum += table_summary_sum
        section = None
        for section_index in reversed(section_rows):
            if section_index <= row_index:
                section_title = str(rows[section_index][0]).strip()
                section = section_lookup.get(section_title)
                break
        if section is None:
            if not sections:
                section = {'titulo': 'General', 'tablas': []}
                sections.append(section)
            else:
                section = sections[0]

        if table_rows:
            section['tablas'].append({
                'titulo': label_header,
                'columna_profesional': (
                    _texto_celda(header_row, professional_column)
                    if professional_column is not None else ''
                ),
                'filas': table_rows,
                'desglose_demografico': demographic_rows,
                'columnas_adicionales': [
                    {
                        'key': column['key'],
                        'label': column['label'],
                        **({'grupo': column['grupo']} if column.get('grupo') else {}),
                    }
                    for column in additional_columns
                ],
                'filas_adicionales': additional_rows,
                'es_seccion_f': is_section_f,
            })

    sheet_code = re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or '')))
    if sheet_code in {
        'A21', 'A23', 'A24', 'A25', 'A26', 'A27', 'A28', 'A29', 'A30',
        'A30AR', 'A31', 'A32', 'A33', 'A34',
    }:
        for section_index in section_rows:
            section_title = str(rows[section_index][0]).strip()
            section_end = next(
                (index for index in section_rows if index > section_index), len(rows)
            )
            table = _rem_tabular_por_seccion(
                rows, section_index, section_end, sheet_code
            )
            section_lookup[section_title]['tablas'] = [table] if table else []

    if sheet_code == 'A19B':
        for section_index in section_rows:
            section_title = str(rows[section_index][0]).strip()
            normalized_section = _normalized_text(section_title)
            if not normalized_section.startswith('SECCION A: ATENCION OFICINAS'):
                continue
            section_end = next(
                (index for index in section_rows if index > section_index), len(rows)
            )
            table = _a19b_tabular_section(rows, section_index, section_end)
            if table:
                section_lookup[section_title]['tablas'] = [table]

    if sheet_code == 'A11A':
        for section_index in section_rows:
            section_title = str(rows[section_index][0]).strip()
            section_end = next(
                (index for index in section_rows if index > section_index), len(rows)
            )
            header_index = next((
                index for index in range(section_index, section_end)
                if (total_col := _find_total_column(rows[index])) is not None
                and not _age_groups(rows, index, total_col)[0]
            ), None)
            if header_index is None:
                continue
            header_row = rows[header_index]
            total_col = _find_total_column(header_row)
            descriptors = [{
                'key': 'a11a_total', 'label': '', 'grupo': 'TOTAL', 'column': total_col,
            }]
            for column, value in enumerate(header_row):
                if column <= total_col or not isinstance(value, str) or not value.strip():
                    continue
                label = ' '.join(value.split())
                descriptors.append({
                    'key': f'a11a_col_{column}', 'label': '',
                    'grupo': label, 'column': column,
                })
            data_rows = []
            additional_rows = []
            for row in rows[header_index + 1:section_end]:
                label = row[0] if row else None
                label = str(label).strip() if isinstance(label, str) else ''
                if not label or _normalized_text(label).startswith('TOTAL'):
                    continue
                values = []
                for descriptor in descriptors:
                    column = descriptor['column']
                    number = _number(row[column]) if column < len(row) else None
                    values.append(_format_number(number) if number is not None else '0')
                data_rows.append({
                    'tipo_control': label, 'profesional': '',
                    'total': values[0], 'rango_etario': 'Sin desglose etario',
                    'total_rango': '0', 'tiene_desglose_sexo_etario': False,
                    'masculino_rango': None, 'femenino_rango': None,
                    'masculino_total': None, 'femenino_total': None,
                })
                additional_rows.append({
                    'tipo_control': label, 'profesional': '',
                    'valores_columnas': values,
                })
            if data_rows:
                section = section_lookup[section_title]
                section['tablas'].append({
                    'titulo': 'Resumen de la sección',
                    'filas': data_rows,
                    'columnas_adicionales': descriptors,
                    'filas_adicionales': additional_rows,
                    'es_rem_tabular': True,
                })

    if re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A09':
        _reemplazar_tabla_a09_c(sections, rows)
        _reemplazar_tabla_a09_f(sections, rows)
        _reemplazar_tabla_a09_f1(sections, rows)
        _reemplazar_tabla_a09_g(sections, rows)
        _reemplazar_tabla_a09_h(sections, rows)
        _reemplazar_tabla_a09_i(sections, rows)
        a09_specs = [
            {
                'section': 'SECCION D', 'header': 'ESPECIALIDAD',
                'groups': [
                    ('Interconsultas generadas según origen', 3, ['Total', 'APS', 'Especialidades', 'Hospitalizado', 'Urgencia']),
                    ('Pertinencia según origen', 8, ['Total', 'APS', 'Especialidades', 'Hospitalizado', 'Urgencia']),
                    ('Priorización destino', 13, ['Total']),
                ],
                'start': 2, 'label_cols': (0, 1),
            },
            {
                'section': 'SECCION E', 'header': 'JORNADA',
                'groups': [('Consultas', 3, ['Total', 'Hombres', 'Mujeres'])],
                'start': 2, 'label_cols': (0, 1),
            },
            {
                'section': 'SECCION K', 'header': 'ESPECIALIDADES',
                'groups': [('Consultorías', 2, [
                    'N° Consultorías', 'Casos revisados por el equipo', 'Casos atendidos',
                ])],
                'start': 1, 'label_cols': (0,),
            },
        ]
        for spec in a09_specs:
            section_index = next((
                index for index in section_rows
                if _normalized_text(rows[index][0]).startswith(spec['section'])
            ), None)
            if section_index is None:
                continue
            section_end = next((index for index in section_rows if index > section_index), len(rows))
            header_index = next((
                index for index in range(section_index + 1, section_end)
                if any(
                    isinstance(value, str) and spec['header'] in _normalized_text(value)
                    for value in rows[index]
                )
            ), None)
            if header_index is None:
                continue
            descriptors = [
                {'key': f'a09_{column}', 'label': label, 'grupo': group, 'column': column}
                for group, start_column, labels in spec['groups']
                for offset, label in enumerate(labels)
                for column in [start_column + offset]
            ]
            rows_a09 = []
            extra_rows_a09 = []
            last_parent = ''
            for row in rows[header_index + spec['start']:section_end]:
                label_values = [
                    row[index] if index < len(row) else None
                    for index in spec['label_cols']
                ]
                first = label_values[0] if label_values else None
                second = label_values[1] if len(label_values) > 1 else None
                first = str(first).strip() if isinstance(first, str) and first.strip() else ''
                second = str(second).strip() if isinstance(second, str) and second.strip() else ''
                if first:
                    last_parent = first
                label = ' / '.join(part for part in (last_parent if second else first, second) if part)
                if not label or _normalized_text(label).startswith('TOTAL'):
                    continue
                values = []
                for descriptor in descriptors:
                    column = descriptor['column']
                    number = _number(row[column]) if column < len(row) else None
                    values.append(_format_number(number) if number is not None else '0')
                rows_a09.append({
                    'tipo_control': label, 'profesional': '',
                    'total': values[0] if values else '0',
                    'rango_etario': 'Sin desglose etario', 'total_rango': '0',
                    'tiene_desglose_sexo_etario': False,
                    'masculino_rango': None, 'femenino_rango': None,
                    'masculino_total': None, 'femenino_total': None,
                    **(
                        {'categorias_jerarquicas': [last_parent, second]}
                        if len(spec['label_cols']) > 1 else {}
                    ),
                })
                extra_rows_a09.append({
                    'tipo_control': label, 'profesional': '',
                    'valores_columnas': values,
                    **(
                        {'categorias_jerarquicas': [last_parent, second]}
                        if len(spec['label_cols']) > 1 else {}
                    ),
                })
            section_title = str(rows[section_index][0]).strip()
            section = section_lookup[section_title]
            section['tablas'].append({
                'titulo': spec['header'].title(),
                'filas': rows_a09,
                'columnas_adicionales': descriptors,
                'filas_adicionales': extra_rows_a09,
                'es_rem_tabular': True,
                **(
                    {
                        'columnas_etiqueta': [
                            _texto_celda(rows[header_index], column)
                            for column in spec['label_cols']
                        ],
                    }
                    if len(spec['label_cols']) > 1 else {}
                ),
            })

    if re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A07':
        _reemplazar_tablas_a07_subsecciones(sections, rows)
        _reemplazar_tabla_a07_a1(sections, rows)
        _reemplazar_tabla_a07_b(sections, rows)
        _reemplazar_tabla_a07_c(sections, rows)
        _reemplazar_tabla_a07_d(sections, rows)
        section_index = next(
            (index for index in section_rows
             if _normalized_text(rows[index][0]).startswith('SECCION A')
             and 'CONSULTAS MEDICAS DE ESPECIALIDAD' in _normalized_text(rows[index][0])),
            None,
        )
        if section_index is not None:
            section_end = next((index for index in section_rows if index > section_index), len(rows))
            header_row_index = section_index + 1
            range_row_index = header_row_index + 2
            rangos_a07 = [
                {'nombre': str(value).strip()}
                for value in rows[range_row_index][2:20]
                if value is not None
            ]
            columnas_a07 = [
                {'key': 'hombres_total', 'label': 'Hombres', 'column': 22},
                {'key': 'mujeres_total', 'label': 'Mujeres', 'column': 23},
            ]
            for label, start in (('Menores de 18 años', 24), ('De 18 y más años', 28)):
                for offset, sublabel in enumerate((
                    'Total', 'APS', 'CAE/CDT/CRS/Hospitalización', 'Urgencia'
                )):
                    col = start + offset
                    columnas_a07.append({
                        'key': f'a07_{col}',
                        'label': f'{label} | {sublabel}',
                        'column': col,
                    })
            columnas_a07.extend([
                {'key': 'a07_32', 'label': 'Menor de 18 años', 'column': 32},
                {'key': 'a07_33', 'label': 'De 18 y más años', 'column': 33},
            ])
            filas_a07 = []
            filas_adicionales_a07 = []
            tipos_a07 = []
            total_a07 = Decimal('0')
            for row_index in range(header_row_index + 3, section_end):
                row = rows[row_index]
                label = str(row[0]).strip() if row and row[0] is not None else ''
                if not label:
                    continue
                if _normalized_text(label) == 'TOTAL':
                    continue
                if _number(row[1] if len(row) > 1 else None) is None:
                    continue
                total = _number(row[1]) or Decimal('0')
                total_a07 += total
                tipos_a07.append(label)
                valores_adicionales = [
                    _format_number(_number(row[col]) or Decimal('0'))
                    for col in range(21, 34)
                ]
                filas_adicionales_a07.append({
                    'tipo_control': label,
                    'profesional': '',
                    'valores_columnas': valores_adicionales,
                })
                for index, rango in enumerate(rangos_a07):
                    valor_rango = _number(row[index + 2] if index + 2 < len(row) else None)
                    filas_a07.append({
                        'tipo_control': label,
                        'profesional': '',
                        'total': _format_number(total),
                        'rango_etario': rango['nombre'],
                        'total_rango': _format_number(valor_rango) if valor_rango is not None else '0',
                        'tiene_desglose_sexo_etario': False,
                        'masculino_rango': None,
                        'femenino_rango': None,
                        'masculino_total': _format_number(_number(row[21]) or Decimal('0')),
                        'femenino_total': _format_number(_number(row[22]) or Decimal('0')),
                    })
            section_title = str(rows[section_index][0]).strip()
            section = section_lookup[section_title]
            section['tablas'] = []
            section['tablas'].insert(0, {
                'titulo': str(rows[header_row_index][0]).strip(),
                'filas': filas_a07,
                'desglose_demografico': [],
                'columnas_adicionales': [
                    {'key': item['key'], 'label': item['label']} for item in columnas_a07
                ],
                'filas_adicionales': filas_adicionales_a07,
                'rangos_info': rangos_a07,
                'es_rem_a07': True,
            })
            age_ranges.extend(item['nombre'] for item in rangos_a07)
            tipos_control.extend(tipos_a07)
            total_sum += total_a07
            _reemplazar_tabla_a07_a1(sections, rows)

    section_d_index = next(
        (
            index for index in section_rows
            if _normalized_text(rows[index][0]).startswith(
                'SECCION D: CONTROL DE SALUD INTEGRAL DE ADOLESCENTES'
            )
        ),
        None,
    )
    if section_d_index is not None:
        section_d_end = next(
            (
                index for index in section_rows
                if index > section_d_index
            ),
            len(rows),
        )
        section_d_table = _section_d_table(
            rows,
            section_d_index,
            section_d_end,
        )
        if section_d_table:
            section_title = str(rows[section_d_index][0]).strip()
            section = section_lookup[section_title]
            section['tablas'].append(section_d_table)
            age_ranges.extend(
                row['rango_etario'] for row in section_d_table['filas']
            )
            if section_d_table['filas'][0]['tipo_control'] not in tipos_control:
                tipos_control.append(section_d_table['filas'][0]['tipo_control'])

    section_e_index = next(
        (
            index for index in section_rows
            if _normalized_text(rows[index][0]).startswith(
                'SECCION E: CONTROLES INDIVIDUALES DE SALUD EN ESTABLECIMIENTOS EDUCACIONALES'
            )
        ),
        None,
    )
    if section_e_index is not None:
        section_e_end = next(
            (
                index for index in section_rows
                if index > section_e_index
            ),
            len(rows),
        )
        section_e_table = _section_e_table(
            rows,
            section_e_index,
            section_e_end,
        )
        if section_e_table:
            section_title = str(rows[section_e_index][0]).strip()
            section = section_lookup[section_title]
            section['tablas'].append(section_e_table)
            tipos_control.extend(
                course['tipo_control']
                for course in section_e_table['cursos']
                if course['tipo_control'] not in tipos_control
            )

    section_g_indexes = [
        index for index in section_rows
        if _normalized_text(rows[index][0]).startswith((
            'SECCION G. PROGRAMA DE CANCER DE CUELLO UTERINO: PAP TOMADOS E INFORMADOS',
            'SECCION G.1 PROGRAMA DE CANCER DE CUELLO UTERINO: RESULTADOS DE PAP INFORMADOS',
            'SECCION G.2 PROGRAMA DE CANCER DE CUELLO UTERINO: RESULTADOS DE PAP INFORMADOS',
        ))
    ]
    for section_g_index in section_g_indexes:
        section_g_end = next(
            (index for index in section_rows if index > section_g_index),
            len(rows),
        )
        section_g_table = _section_g_table(rows, section_g_index, section_g_end)
        if not section_g_table:
            continue
        section_title = str(rows[section_g_index][0]).strip()
        section = section_lookup[section_title]
        section['tablas'].append(section_g_table)
        age_ranges.extend(row['rango_etario'] for row in section_g_table['filas'])
        if section_g_table['filas'][0]['tipo_control'] not in tipos_control:
            tipos_control.append(section_g_table['filas'][0]['tipo_control'])

    section_h_indexes = [
        index for index in section_rows
        if _normalized_text(rows[index][0]).startswith((
            'SECCION H. PROGRAMA DE CANCER DE CUELLO UTERINO: VPH TOMADOS E INFORMADOS',
            'SECCION H.1 PROGRAMA DE CANCER DE CUELLO UTERINO:',
            'SECCION H.2 PROGRAMA DE CANCER DE CUELLO UTERINO:',
        ))
    ]
    for section_h_index in section_h_indexes:
        section_h_end = next(
            (index for index in section_rows if index > section_h_index),
            len(rows),
        )
        normalized_title = _normalized_text(rows[section_h_index][0])
        subsection = (
            'H.1' if normalized_title.startswith('SECCION H.1 ')
            else 'H.2' if normalized_title.startswith('SECCION H.2 ')
            else 'H'
        )
        section_h_table = _section_h_table(
            rows,
            section_h_index,
            section_h_end,
            subsection=subsection,
        )
        if section_h_table:
            section_title = str(rows[section_h_index][0]).strip()
            section = section_lookup[section_title]
            section['tablas'].append(section_h_table)
            age_ranges.extend(row['rango_etario'] for row in section_h_table['filas'])
            if section_h_table['filas'][0]['tipo_control'] not in tipos_control:
                tipos_control.append(section_h_table['filas'][0]['tipo_control'])

    if not any(section['tablas'] for section in sections):
        filas_genericas = []
        for row in rows:
            numeric_columns = [
                index for index, value in enumerate(row)
                if _number(value) is not None
            ]
            if not numeric_columns:
                continue
            total_column = numeric_columns[0]
            label_candidates = [
                value for value in row[:total_column]
                if isinstance(value, str) and value.strip()
            ]
            if not label_candidates:
                continue
            label = str(label_candidates[-1]).strip()
            if _normalized_text(label).startswith(
                ('ANO', 'MES', 'ESTABLECIMIENTO', 'SERVICIO', 'COMUNA', 'MINISTERIO')
            ):
                continue
            if label not in tipos_control:
                tipos_control.append(label)

            total = _number(row[total_column])
            filas_genericas.append({
                'tipo_control': label,
                'profesional': '',
                'total': _format_number(total),
                'rango_etario': 'Sin desglose etario',
                'total_rango': '0',
                'pueblos_originarios': '0',
                'migrantes': '0',
            })
            total_sum += total
            total_rows_count += 1

        if filas_genericas:
            sections.append({
                'titulo': 'Datos informados (sin secciones identificadas)',
                'tablas': [{
                    'titulo': 'Datos disponibles en la hoja',
                    'filas': filas_genericas,
                }],
            })

    age_ranges = list(dict.fromkeys(age_ranges))
    is_rem_a04 = (
        'REM-A04' in _normalized_text(str(title or ''))
        or re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A04'
    )
    if is_rem_a04:
        for prefijo in (
            'SECCION B:',
            'SECCION C:',
            'SECCION D:',
            'SECCION E:',
            'SECCION F:',
            'SECCION G:',
            'SECCION H.1',
            'SECCION H.2',
            'SECCION I.1 ',
            'SECCION I.2',
            'SECCION J:',
        ):
            _reemplazar_tabla_a04_b_e(sections, rows, prefijo)
        _reemplazar_tabla_a04_j(sections, rows)
        _reemplazar_tabla_a04_k(sections, rows)
        _reemplazar_tabla_a04_l(sections, rows)
        _reemplazar_tabla_a04_m(sections, rows)
        _reemplazar_tabla_a04_n(sections, rows)
        _reemplazar_tabla_a04_o(sections, rows)
        _reemplazar_tabla_a04_p(sections, rows)
        _reemplazar_tabla_a04_q(sections, rows)
        _reemplazar_tabla_a04_r(sections, rows)
        _reemplazar_tabla_a04_s(sections, rows)
        _reemplazar_tabla_a04_t(sections, rows)
        _reemplazar_tabla_a04_u(sections, rows)
    is_rem_a05 = (
        'REM-A05' in _normalized_text(str(title or ''))
        or re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A05'
    )
    if is_rem_a05:
        _reemplazar_tabla_a05_a(sections, rows)
        _reemplazar_tabla_a05_q(sections, rows)
        _reemplazar_tabla_a05_b(sections, rows)
        _reemplazar_tabla_a05_c(sections, rows)
        _reemplazar_tabla_a05_c1(sections, rows)
        _reemplazar_tabla_a05_c2(sections, rows)
        _reemplazar_tabla_a05_d_e(sections, rows)
        _reemplazar_tabla_a05_f(sections, rows)
        _reemplazar_tabla_a05_f1(sections, rows)
        _reemplazar_tabla_a05_g(sections, rows)
        _reemplazar_tabla_a05_h(sections, rows)
        _reemplazar_tabla_a05_i(sections, rows)
        _reemplazar_tabla_a05_j(sections, rows)
        _reemplazar_tabla_a05_k(sections, rows)
        _reemplazar_tabla_a05_l(sections, rows)
        _reemplazar_tabla_a05_m(sections, rows)
        _reemplazar_tabla_a05_n(sections, rows)
        _reemplazar_tabla_a05_o(sections, rows)
        _reemplazar_tabla_a05_p(sections, rows)
        _reemplazar_tabla_a05_r(sections, rows)
        for codigo in ('V', 'W', 'X'):
            _reemplazar_tabla_a05_vwx(sections, rows, codigo)
        for codigo in ('Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X'):
            _reemplazar_tabla_a05_qx(sections, rows, codigo)
    is_rem_a06 = (
        'REM-A06' in _normalized_text(str(title or ''))
        or re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or ''))) == 'A06'
    )
    if is_rem_a06:
        _reemplazar_tabla_a06_a1(sections, rows)
        _reemplazar_tabla_a06_b1(sections, rows)
        _reemplazar_tabla_a06_a3(sections, rows)
        _reemplazar_tabla_a06_a2(sections, rows)
        _reemplazar_tabla_a06_b3(sections, rows)
        _reemplazar_tabla_a06_b4(sections, rows)
        _reemplazar_tabla_a06_c(sections, rows)
        _reemplazar_tabla_a06_d(sections, rows)
        _reemplazar_tabla_a06_e(sections, rows)
        _reemplazar_tabla_a06_i(sections, rows)
        _reemplazar_tabla_a06_j(sections, rows)
        _reemplazar_tabla_a06_k(sections, rows)
        _reemplazar_tabla_a06_h(sections, rows)
        _reemplazar_tabla_a06_k1(sections, rows)
        _reemplazar_tabla_a06_l(sections, rows)
    sheet_code = re.sub(r'[^A-Z0-9]', '', _normalized_text(str(hoja.title or '')))
    if sheet_code == 'A11':
        _reemplazar_tabla_a11_f(sections, rows)
    if sheet_code == 'A08':
        _reemplazar_tabla_a08_a3(sections, rows)
        _reemplazar_tabla_a08_c(sections, rows)
        _reemplazar_tabla_a08_d(sections, rows)
        _reemplazar_tabla_a08_e(sections, rows)
        _reemplazar_tabla_a08_g1(sections, rows)
        _reemplazar_tabla_a08_h(sections, rows)
        _reemplazar_tabla_a08_i(sections, rows)
        _reemplazar_tabla_a08_j(sections, rows)
        _reemplazar_tabla_a08_k(sections, rows)
        _reemplazar_tabla_a08_l(sections, rows)
        _reemplazar_tabla_a08_m(sections, rows)
        _reemplazar_tabla_a08_n(sections, rows)
        _reemplazar_tabla_a08_p(sections, rows)
        _reemplazar_tabla_a08_r(sections, rows)
    if 'REM-A03' in _normalized_text(str(title or '')):
        for prefijo in (
            'SECCION A.1', 'SECCION A.2', 'SECCION A.3',
            'SECCION A.4', 'SECCION A.5', 'SECCION A.6',
        ):
            _reemplazar_tabla_a03(sections, rows, prefijo)
        _reemplazar_tabla_a03_a5(sections, rows)
        for prefijo in ('SECCION B.1', 'SECCION B.2', 'SECCION B.3', 'SECCION F.1:'):
            _reemplazar_tabla_a03_columnas(sections, rows, prefijo)
        for prefijo in (
            'SECCION C:', 'SECCION D.1:', 'SECCION D.2:', 'SECCION D.3:', 'SECCION D.4:',
            'SECCION D.5:', 'SECCION D.6:', 'SECCION D.6.1:', 'SECCION D.7:', 'SECCION E:',
            'SECCION H:', 'SECCION I:', 'SECCION J:',
        ):
            _reemplazar_tabla_a03(sections, rows, prefijo)
        _tabla_columnas_fijas(
            sections, rows, 'SECCION F:', 2,
            [('Hombres', 4), ('Mujeres', 5), ('Control de Salud de los 18 meses', 6),
             ('Otros controles o consultas', 7), ('Pueblos Originarios', 8), ('Migrantes', 9)],
            cols_etiqueta=3,
        )
        _tabla_columnas_fijas(
            sections, rows, 'SECCION G:', 3,
            [('Ingreso', 2), ('MRS Control: Control sin THM', 3), ('MRS Control: Control con THM', 4)],
        )
    return {
        'titulo': str(title).strip() if title else hoja.title,
        'secciones': sections,
        'rangos_etarios': age_ranges,
        'tipos_control': tipos_control,
        'total_suma': _format_number(total_sum) if total_rows_count else None,
        'filas_con_total': total_rows_count,
    }


def _texto_celda(row, i):
    if i < len(row) and isinstance(row[i], str) and row[i].strip():
        return ' '.join(row[i].split())
    return ''


def _rangos_con_sexo(bloque, fila_edades, fila_sexo, col_total, columnas_origen):
    """Columnas de datos tras el total: pares Hombres/Mujeres por rango y columnas sueltas (SENAME, derivaciones...)."""
    indice_sexo = bloque.index(fila_sexo)
    encabezados = bloque[:indice_sexo]
    ancho = max(len(row) for row in encabezados + [fila_sexo])
    es_hombre = lambda i: _normalized_text(_texto_celda(fila_sexo, i)) in ('HOMBRES', 'MASCULINO')
    es_mujer = lambda i: _normalized_text(_texto_celda(fila_sexo, i)) in ('MUJERES', 'FEMENINO')
    etiquetas = [
        i for i, v in enumerate(fila_edades)
        if isinstance(v, str) and v.strip() and _es_etiqueta_edad(v)
    ]
    pares = [i for i in etiquetas if es_hombre(i) and es_mujer(i + 1)]
    if not pares:
        pares = etiquetas
    resultado = {i: (_texto_celda(fila_edades, i), False) for i in pares}
    cubiertas = {i for c in pares for i in (c, c + 1)}
    superior = encabezados[0] if encabezados else []
    grupo = ''
    for c in range(col_total + 3, ancho):
        propio = _texto_celda(superior, c)
        if propio:
            normal = _normalized_text(propio)
            grupo = '' if (c in columnas_origen or normal.startswith(('RANGO ETARIO Y SEXO', 'TOTAL'))) else propio
        if c in cubiertas or c in columnas_origen:
            continue
        par_sexo = es_hombre(c) and es_mujer(c + 1)
        inferiores = []
        for row in encabezados[1:] + ([] if par_sexo else [fila_sexo]):
            texto = _texto_celda(row, c)
            if texto and texto not in inferiores:
                inferiores.append(texto)
        partes = ([grupo] if grupo else []) + [t for t in inferiores if t != grupo]
        if not partes or (not propio and not inferiores):
            continue
        resultado[c] = (' - '.join(partes), not par_sexo)
        if par_sexo:
            cubiertas.add(c + 1)
    rangos = []
    usados = {}
    for c in sorted(resultado):
        nombre, simple = resultado[c]
        usados[nombre] = usados.get(nombre, 0) + 1
        if usados[nombre] > 1:
            nombre = f'{nombre} ({usados[nombre]})'
        rangos.append((nombre, c, simple))
    return rangos


def _tabla_columnas_fijas(sections, rows, prefijo, filas_encabezado, columnas, cols_etiqueta=1):
    """Tablas de encabezado multinivel (F, G): columnas indicadas a mano, sin total por sexo."""
    seccion = next(
        (s for s in sections if _normalized_text(s['titulo']).startswith(prefijo)),
        None,
    )
    inicio = next(
        (i for i, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith(prefijo)),
        None,
    )
    if seccion is None or inicio is None:
        return
    fin = next(
        (i for i in range(inicio + 1, len(rows))
         if rows[i] and _es_titulo_seccion(rows[i][0])),
        len(rows),
    )
    filas = []
    actividad = bloque_b = ''
    for row in rows[inicio + 1 + filas_encabezado:fin]:
        a = _texto_celda(row, 0)
        b = _texto_celda(row, 1) if cols_etiqueta > 1 else ''
        c = _texto_celda(row, 2) if cols_etiqueta > 2 else ''
        if a.startswith('*'):
            continue
        if a:
            actividad, bloque_b = a, ''
        if b:
            bloque_b = b
        if not (a or b or c):
            continue
        resultado = ' / '.join(x for x in (bloque_b, c) if x)
        nombre = f'{actividad}: {resultado}' if resultado else actividad
        for titulo, col in columnas:
            valor = _number(row[col]) if col < len(row) else None
            filas.append({
                'tipo_control': nombre,
                'actividad': actividad,
                'resultado': resultado,
                'profesional': '',
                'total': '0',
                'rango_etario': titulo,
                'total_rango': _format_number(valor),
                'tiene_desglose_sexo_etario': False,
                'sin_sexo': True,
                'sin_total': True,
                'pueblos_originarios': '0',
                'migrantes': '0',
            })
    if filas:
        tabla = seccion['tablas'][0] if seccion['tablas'] else {
            'titulo': seccion['titulo'],
            'desglose_demografico': [], 'columnas_adicionales': [],
            'filas_adicionales': [], 'es_seccion_f': False,
        }
        tabla['filas'] = filas
        seccion['tablas'] = [tabla]
        return

    if codigo == 'J':
        profesionales = [
            ('Médico/a', 2),
            ('Odontólogo', 3),
            ('Enfermera/o', 4),
            ('Matrona/ón', 5),
            ('Nutricionista', 6),
            ('Técnico en Enfermería', 7),
            ('Trabajador Social', 8),
            ('Psicólogo', 9),
            ('Químico Farmacéutico', 10),
            ('Otros', 11),
        ]
        filas = []
        for row in rows[inicio + 1:fin]:
            tipo = _texto_celda(row, 0)
            if not tipo:
                continue
            tipo_normalizado = _normalized_text(tipo)
            if tipo_normalizado not in {'TERRESTRE', 'AEREA', 'MARITIMA'}:
                continue
            n_rondas = _zero_or_format(row[1]) if 1 < len(row) else '0'
            compras = _zero_or_format(row[12]) if 12 < len(row) else '0'
            for label, column in profesionales:
                filas.append({
                    'tipo_control': tipo.title(),
                    'ronda': tipo.title(),
                    'profesional': '',
                    'profesional': label,
                    'rango_etario': 'Sin desglose etario',
                    'total': '0',
                    'total_rango': '0',
                    'n_rondas': n_rondas,
                    'participantes': _zero_or_format(row[column]) if column < len(row) else '0',
                    'compra_servicio': compras,
                    'sin_sexo': True,
                })
        tabla = {
            'titulo': 'Rondas por tipo y profesional',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': [],
            'es_seccion_j': True,
        }
        seccion['tablas'] = [tabla]


def _reemplazar_tabla_a04_b_e(sections, rows, prefijo):
    """Tablas específicas de las secciones B-E de REM-A04."""
    seccion = next(
        (
            seccion for seccion in sections
            if _normalized_text(seccion['titulo']).startswith(prefijo)
            or (
                prefijo.startswith('SECCION I.1')
                and 'SECCION I.1' in _normalized_text(seccion['titulo'])
            )
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith(prefijo)
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    codigo_match = re.match(r'SECCI[ÓO]N\s+([A-Z])(?:\.\d+)?\b', _normalized_text(prefijo))
    codigo = codigo_match.group(1) if codigo_match else ''

    if codigo == 'Q':
        rangos = [
            ('0 - 4 años', 5),
            ('5 - 9 años', 7),
            ('10 - 14 años', 9),
            ('15 - 19 años', 11),
            ('20 - 24 años', 13),
            ('25 - 29 años', 15),
            ('30 - 34 años', 17),
            ('35 - 39 años', 19),
            ('40 - 44 años', 21),
            ('45 - 49 años', 23),
            ('50 - 54 años', 25),
            ('55 - 59 años', 27),
            ('60 - 64 años', 29),
            ('65 - 69 años', 31),
            ('70 - 74 años', 33),
            ('75 - 79 años', 35),
            ('80 y más años', 37),
            ('65 - 69 años', 31),
            ('70 - 74 años', 33),
            ('75 - 79 años', 35),
            ('80 y más años', 37),
            ('65 - 69 años', 31),
            ('70 - 74 años', 33),
            ('75 - 79 años', 35),
            ('80 y más años', 37),
            ('65 - 69 años', 31),
            ('70 - 74 años', 33),
            ('75 - 79 años', 35),
            ('80 y más años', 37),
            ('65 - 69 años', 31),
            ('70 - 74 años', 33),
            ('75 - 79 años', 35),
            ('80 y más años', 37),
        ]
        filas = []
        condicion = ''
        conteos = {}
        for row in rows[inicio + 5:fin]:
            principal = _texto_celda(row, 0)
            subcondicion = _texto_celda(row, 1)
            if principal:
                condicion = principal
            if not subcondicion:
                continue
            if _normalized_text(subcondicion).startswith('TOTAL'):
                continue
            filas.append({
                'tipo_control': condicion,
                'subtipo': subcondicion,
                'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'hospitalizacion_domiciliaria': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'rangos': [
                    {
                        'rango_etario': label,
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for label, column in rangos
                ],
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'demencia': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[45]) if 45 < len(row) else '0',
                'trans_femenino': _zero_or_format(row[46]) if 46 < len(row) else '0',
                'cuidadores_demencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'demencia': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[45]) if 45 < len(row) else '0',
                'trans_femenino': _zero_or_format(row[46]) if 46 < len(row) else '0',
                'cuidadores_demencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'demencia': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[45]) if 45 < len(row) else '0',
                'trans_femenino': _zero_or_format(row[46]) if 46 < len(row) else '0',
                'cuidadores_demencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'demencia': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[45]) if 45 < len(row) else '0',
                'trans_femenino': _zero_or_format(row[46]) if 46 < len(row) else '0',
                'cuidadores_demencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
                'egresos_total': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'egresos_por_alta': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'egresos_por_abandono': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'trans_femenino': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[45]) if 45 < len(row) else '0',
                'migrantes': _zero_or_format(row[46]) if 46 < len(row) else '0',
                'sename': _zero_or_format(row[47]) if 47 < len(row) else '0',
                'snpe': _zero_or_format(row[48]) if 48 < len(row) else '0',
            })
        for fila in filas:
            conteos[fila['tipo_control']] = conteos.get(fila['tipo_control'], 0) + 1
        tipo_anterior = None
        for fila in filas:
            if fila['tipo_control'] != tipo_anterior:
                fila['mostrar_tipo_control'] = True
                fila['tipo_control_rowspan'] = conteos[fila['tipo_control']]
                tipo_anterior = fila['tipo_control']
            else:
                fila['mostrar_tipo_control'] = False
                fila['tipo_control_rowspan'] = 1
        seccion['tablas'] = [{
            'titulo': 'Infecciones de transmisión sexual',
            'filas': [],
            'filas_q': filas,
            'rangos_q': rangos,
            'es_seccion_q': True,
            'es_seccion_qx': False,
        }]
        return

    if codigo == 'B':
        header_row = rows[inicio + 1]
        sex_row = rows[inicio + 3] if inicio + 3 < fin else ()
        age_row = rows[inicio + 2] if inicio + 2 < fin else ()
        age_ranges = []
        for column, value in enumerate(age_row):
            if column >= 4 and isinstance(value, str) and _es_etiqueta_edad(value):
                age_ranges.append((value.strip(), column))
        filas = []
        additional_rows = []
        for row in rows[inicio + 5:fin]:
            professional = _texto_celda(row, 0)
            if not professional or professional.startswith('SECCIÓN'):
                continue
            ambos = _number(row[1]) if 1 < len(row) else None
            hombres = _number(row[2]) if 2 < len(row) else None
            mujeres = _number(row[3]) if 3 < len(row) else None
            for rango, column in age_ranges:
                masculino = _number(row[column]) if column < len(row) else None
                femenino = _number(row[column + 1]) if column + 1 < len(row) else None
                filas.append({
                    'tipo_control': professional,
                    'profesional': professional,
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(
                        (masculino or Decimal('0')) + (femenino or Decimal('0'))
                    ),
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': _format_number(masculino),
                    'femenino_rango': _format_number(femenino),
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': '0',
                    'migrantes': '0',
                })
            additional_rows.append({
                'tipo_control': professional,
                'profesional': professional,
                'mejor_ninez': _format_number(_number(row[44])) if 44 < len(row) else '0',
                'sename': _format_number(_number(row[43])) if 43 < len(row) else '0',
                'migrantes': _format_number(_number(row[41])) if 41 < len(row) else '0',
                'pueblos_originarios': _format_number(_number(row[40])) if 40 < len(row) else '0',
                'valores_columnas': [],
            })
        tabla = {
            'titulo': 'Consultas de profesionales no médicos',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': additional_rows,
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'C':
        filas = []
        additional_rows = []
        for row in rows[inicio + 2:fin]:
            professional = _texto_celda(row, 0)
            if not professional or professional.startswith('SECCIÓN'):
                continue
            ambos = _number(row[1]) if 1 < len(row) else None
            hombres = _number(row[2]) if 2 < len(row) else None
            mujeres = _number(row[3]) if 3 < len(row) else None
            age_row = rows[inicio + 1]
            sex_row = rows[inicio + 3]
            for column in range(4, 12, 2):
                label = _texto_celda(rows[inicio + 2], column)
                if not label:
                    continue
                masculino = _number(row[column]) if column < len(row) else None
                femenino = _number(row[column + 1]) if column + 1 < len(row) else None
                filas.append({
                    'tipo_control': professional,
                    'profesional': professional,
                    'total': _format_number(ambos) or '0',
                    'rango_etario': label,
                    'total_rango': _format_number(
                        (masculino or Decimal('0')) + (femenino or Decimal('0'))
                    ),
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': _format_number(masculino),
                    'femenino_rango': _format_number(femenino),
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': _format_number(_number(row[27])) if 27 < len(row) else '0',
                    'migrantes': _format_number(_number(row[28])) if 28 < len(row) else '0',
                })
            identity_trans = _number(row[23]) if 23 < len(row) else None
            identity_no_binario = _number(row[24]) if 24 < len(row) else None
            additional_rows.append({
                'tipo_control': professional,
                'profesional': professional,
                'identidad_trans_masculino': _format_number(identity_trans) if identity_trans is not None else '0',
                'identidad_no_binario': _format_number(identity_no_binario) if identity_no_binario is not None else '0',
                'personas_discapacidad': _format_number(_number(row[25])) if 25 < len(row) else '0',
                'espacios_amigables': _format_number(_number(row[26])) if 26 < len(row) else '0',
                'pueblos_originarios': _format_number(_number(row[27])) if 27 < len(row) else '0',
                'migrantes': _format_number(_number(row[28])) if 28 < len(row) else '0',
                'valores_columnas': [],
            })
        tabla = {
            'titulo': 'Consultas anticoncepción de emergencia',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': additional_rows,
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'D':
        filas = []
        additional_rows = []
        age_row = rows[inicio + 2] if inicio + 2 < fin else ()
        jornada = 'Tipo de jornada'
        for row in rows[inicio + 3:fin]:
            if not row or not isinstance(row[0], str) or not row[0].strip():
                continue
            label = row[0].strip()
            normalized_label = _normalized_text(label)
            if normalized_label.startswith('HORARIO CONTINUADO'):
                display_label = 'Horario continuado'
                jornada = 'Horario continuado'
            elif normalized_label.startswith('MEDICO'):
                display_label = f'{jornada}: Médico/a'
            elif normalized_label.startswith('OTROS PROFESIONALES'):
                display_label = f'{jornada}: Otros profesionales'
            elif normalized_label.startswith('SABADO'):
                display_label = 'Sábado, domingo o festivos'
                jornada = 'Sábado, domingo o festivos'
            else:
                display_label = label
            ambos = _number(row[1]) if 1 < len(row) else None
            hombres = _number(row[2]) if 2 < len(row) else None
            mujeres = _number(row[3]) if 3 < len(row) else None
            for column in range(4, 22):
                rango = _texto_celda(age_row, column)
                if not rango:
                    continue
                valor = _number(row[column]) if column < len(row) else None
                filas.append({
                    'tipo_control': display_label,
                    'profesional': '',
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(valor) if valor is not None else '0',
                    'tiene_desglose_sexo_etario': False,
                    'sin_sexo': True,
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': _format_number(_number(row[22])) if 22 < len(row) else '0',
                    'migrantes': _format_number(_number(row[23])) if 23 < len(row) else '0',
                })
            additional_rows.append({
                'tipo_control': display_label,
                'ambos': _format_number(ambos) or '0',
                'hombres': _format_number(hombres) or '0',
                'mujeres': _format_number(mujeres) or '0',
                'pueblos_originarios': _format_number(_number(row[22])) if 22 < len(row) else '0',
                'migrantes': _format_number(_number(row[23])) if 23 < len(row) else '0',
                'valores_columnas': [],
            })
        resumen_directo = []
        for row in rows[inicio + 5:fin]:
            label = _texto_celda(row, 0)
            normalized_label = _normalized_text(label)
            if normalized_label.startswith('HORARIO CONTINUADO'):
                resumen_directo.append({
                    'tipo_control': label,
                    'ambos': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'hombres': _format_number(_number(row[2])) if 2 < len(row) else '0',
                    'mujeres': _format_number(_number(row[3])) if 3 < len(row) else '0',
                    'pueblos_originarios': _format_number(_number(row[22])) if 22 < len(row) else '0',
                    'migrantes': _format_number(_number(row[23])) if 23 < len(row) else '0',
                    'valores_columnas': [],
                })
            elif normalized_label.startswith(('MEDICO/A', 'MEDICO')) and len(resumen_directo) == 1:
                resumen_directo.append({
                    'tipo_control': label,
                    'ambos': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'hombres': _format_number(_number(row[2])) if 2 < len(row) else '0',
                    'mujeres': _format_number(_number(row[3])) if 3 < len(row) else '0',
                    'pueblos_originarios': _format_number(_number(row[22])) if 22 < len(row) else '0',
                    'migrantes': _format_number(_number(row[23])) if 23 < len(row) else '0',
                    'valores_columnas': [],
                })
            elif normalized_label.startswith('OTROS PROFESIONALES') and len(resumen_directo) == 2:
                resumen_directo.append({
                    'tipo_control': label,
                    'ambos': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'hombres': _format_number(_number(row[2])) if 2 < len(row) else '0',
                    'mujeres': _format_number(_number(row[3])) if 3 < len(row) else '0',
                    'pueblos_originarios': _format_number(_number(row[22])) if 22 < len(row) else '0',
                    'migrantes': _format_number(_number(row[23])) if 23 < len(row) else '0',
                    'valores_columnas': [],
                })
            if len(resumen_directo) == 3:
                break
        if len(resumen_directo) >= 3:
            additional_rows = resumen_directo[:3] + additional_rows[3:]
        tabla = {
            'titulo': 'Consultas en horario continuado',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': additional_rows,
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'E':
        filas = []
        for row in rows[inicio + 1:fin]:
            professional = _texto_celda(row, 0)
            if not professional or professional.startswith('SECCIÓN'):
                continue
            total = _number(row[1]) if 1 < len(row) else None
            if professional.upper() in {'PROFESIONAL', 'TOTAL'}:
                continue
            if total is None:
                continue
            filas.append({
                'tipo_control': professional,
                'profesional': professional,
                'total': _format_number(total) or '0',
                'rango_etario': 'Sin desglose etario',
                'total_rango': _format_number(total) or '0',
                'tiene_desglose_sexo_etario': False,
                'sin_sexo': True,
                'sin_total': True,
                'pueblos_originarios': '0',
                'migrantes': '0',
            })
        tabla = {
            'titulo': 'Consulta abreviada',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': [],
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'F':
        filas = []
        componente_actual = ''
        for row in rows[inicio + 5:fin]:
            componente = _texto_celda(row, 0)
            tipo = _texto_celda(row, 1)
            if componente:
                componente_actual = componente
            if not componente:
                componente = componente_actual
            if tipo:
                name = f'{componente}: {tipo}' if componente else tipo
            else:
                name = componente
            if not name:
                continue
            ambos = _number(row[2]) if 2 < len(row) else None
            hombres = _number(row[3]) if 3 < len(row) else None
            mujeres = _number(row[4]) if 4 < len(row) else None
            for column in range(5, 39, 2):
                rango = _texto_celda(rows[inicio + 2], column)
                if not rango:
                    continue
                masculino = _number(row[column]) if column < len(row) else None
                femenino = _number(row[column + 1]) if column + 1 < len(row) else None
                filas.append({
                    'tipo_control': name,
                    'actividad': componente,
                    'resultado': tipo,
                    'profesional': '',
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(
                        (masculino or Decimal('0')) + (femenino or Decimal('0'))
                    ),
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': _format_number(masculino),
                    'femenino_rango': _format_number(femenino),
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': '0',
                    'migrantes': '0',
                    'pueblos_no_originarios': '0',
                })
        additional_rows = []
        for row in rows[inicio + 4:fin]:
            tipo = _texto_celda(row, 1)
            if tipo:
                key = 'pueblos_originarios' if 'ORIGINARIO' in tipo.upper() and 'NO' not in tipo.upper() else 'pueblos_no_originarios'
                additional_rows.append({
                    'tipo_control': tipo,
                    key: _format_number(_number(row[2])) if 2 < len(row) else '0',
                    'valores_columnas': [],
                })
        tabla = {
            'titulo': 'Atenciones por sanadores indígenas',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': additional_rows,
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'G':
        filas = []
        professional_actual = ''
        for row in rows[inicio + 4:fin]:
            professional = _texto_celda(row, 0)
            prestacion = _texto_celda(row, 1)
            if professional:
                professional_actual = professional
            elif not professional:
                professional = professional_actual
            if not (professional or prestacion):
                continue
            name = f'{professional}: {prestacion}' if professional and prestacion else (professional or prestacion)
            ambos = _number(row[2]) if 2 < len(row) else None
            hombres = _number(row[3]) if 3 < len(row) else None
            mujeres = _number(row[4]) if 4 < len(row) else None
            for column in range(5, 35, 2):
                rango = _texto_celda(rows[inicio + 2], column)
                if not rango:
                    continue
                masculino = _number(row[column]) if column < len(row) else None
                femenino = _number(row[column + 1]) if column + 1 < len(row) else None
                filas.append({
                    'tipo_control': name,
                    'actividad': professional,
                    'resultado': prestacion,
                    'profesional': professional,
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(
                        (masculino or Decimal('0')) + (femenino or Decimal('0'))
                    ),
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': _format_number(masculino),
                    'femenino_rango': _format_number(femenino),
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': _format_number(_number(row[37])) if 37 < len(row) else '0',
                    'migrantes': _format_number(_number(row[38])) if 38 < len(row) else '0',
                    'gestantes': _format_number(_number(row[35])) if 35 < len(row) else '0',
                    'post_parto': _format_number(_number(row[36])) if 36 < len(row) else '0',
                    'espacios_amigables': _format_number(_number(row[39])) if 39 < len(row) else '0',
                })
        tabla = {
            'titulo': 'Intervención individual del usuario',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': [],
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'H':
        filas = []
        partition = ''
        es_h2 = 'H.2' in _normalized_text(prefijo) or 'H.2' in _normalized_text(rows[inicio][0])
        for row in rows[inicio + 3:fin]:
            component = _texto_celda(row, 0)
            if not component:
                continue
            if component.strip().lower() in {'atención farmacéutica', 'farmacovigilancia'}:
                partition = component
                continue
            filas.append({
                'tipo_control': partition,
                'actividad': partition,
                'resultado': component,
                'profesional': '',
                'total': (
                    _zero_or_format(row[1])
                    if es_h2 and 1 < len(row)
                    else _zero_or_format(row[2]) if 2 < len(row)
                    else '0'
                ),
                'rango_etario': 'Sin desglose etario',
                'total_rango': (
                    _zero_or_format(row[1])
                    if es_h2 and 1 < len(row)
                    else _zero_or_format(row[2]) if 2 < len(row)
                    else '0'
                ),
                'tiene_desglose_sexo_etario': False,
                'sin_sexo': True,
                'atencion_abierta': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'atencion_cerrada': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'establecimientos': _zero_or_format(row[4]) if not es_h2 and 4 < len(row) else '0',
                'domicilio': _zero_or_format(row[5]) if 5 < len(row) else '0',
                'urgencia': _zero_or_format(row[4]) if es_h2 and 4 < len(row) else '0',
            })
        tabla = {
            'titulo': 'Servicios farmacéuticos',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': [],
            'es_seccion_h1': True,
            'es_seccion_h2': es_h2,
        }
        seccion['tablas'] = [tabla]
        return

    if codigo == 'I':
        filas = []
        fila_total_i1 = None
        subsection = 'I.2' if 'I.2' in _normalized_text(prefijo) else 'I.1'
        for row in rows[inicio + 4:fin]:
            tipo = _texto_celda(row, 0)
            if not tipo:
                continue
            if tipo.upper() == 'TOTAL':
                if subsection == 'I.1':
                    fila_total_i1 = row
                continue
            if subsection == 'I.1':
                filas.append({
                    'tipo_control': tipo,
                    'profesional': '',
                    'total': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'rango_etario': 'Sin desglose etario',
                    'total_rango': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'sin_sexo': True,
                    'despacho_total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    'despacho_completo': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'despacho_parcial': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'lugar_centro': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'lugar_domicilio': _zero_or_format(row[5]) if 5 < len(row) else '0',
                    'prescripciones_emitidas': _zero_or_format(row[6]) if 6 < len(row) else '0',
                    'prescripciones_rechazadas': _zero_or_format(row[7]) if 7 < len(row) else '0',
                    'coordinacion_centro': _zero_or_format(row[8]) if 8 < len(row) else '0',
                    'coordinacion_domicilio': _zero_or_format(row[9]) if 9 < len(row) else '0',
                    'oportunidad': _zero_or_format(row[10]) if 10 < len(row) else '0',
                    'cardio_completo_oportuno': _zero_or_format(row[11]) if 11 < len(row) else '0',
                    'cardio_despacho_completo': _zero_or_format(row[12]) if 12 < len(row) else '0',
                    'cardio_despacho_parcial': _zero_or_format(row[13]) if 13 < len(row) else '0',
                    'cardio_emitidas': _zero_or_format(row[14]) if 14 < len(row) else '0',
                    'cardio_rechazadas': _zero_or_format(row[15]) if 15 < len(row) else '0',
                    'urgencia_recetas': _zero_or_format(row[16]) if 16 < len(row) else '0',
                    'urgencia_prescripciones': _zero_or_format(row[17]) if 17 < len(row) else '0',
                })
            else:
                tipo_normalizado = _normalized_text(tipo)
                if tipo_normalizado not in {'ATENCION CERRADA', 'ATENCION ABIERTA', 'URGENCIA'}:
                    continue
                filas.append({
                    'tipo_control': tipo,
                    'profesional': '',
                    'total': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'rango_etario': 'Sin desglose etario',
                    'total_rango': _format_number(_number(row[1])) if 1 < len(row) else '0',
                    'sin_sexo': True,
                    'despacho_total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    'despacho_completo': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'despacho_parcial': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'lugar_centro': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'lugar_domicilio': _zero_or_format(row[5]) if 5 < len(row) else '0',
                    'lugar_otro_envio': _zero_or_format(row[6]) if 6 < len(row) else '0',
                    'lugar_otro_recibido': _zero_or_format(row[7]) if 7 < len(row) else '0',
                    'prescripciones_emitidas': _zero_or_format(row[8]) if 8 < len(row) else '0',
                    'prescripciones_rechazadas': _zero_or_format(row[9]) if 9 < len(row) else '0',
                    'receta_cheque': _zero_or_format(row[11]) if 11 < len(row) else '0',
                    'receta_medica_retenida': _zero_or_format(row[12]) if 12 < len(row) else '0',
                })
        tabla = {
            'titulo': 'Despacho de recetas ambulatorias' if subsection == 'I.1' else 'Despacho de recetas hospitalarias',
            'filas': filas,
            'desglose_demografico': [],
            'columnas_adicionales': [],
            'filas_adicionales': [],
            'es_seccion_i1': True,
            'es_seccion_i2': subsection == 'I.2',
        }
        if subsection == 'I.1' and fila_total_i1 is not None:
            tabla['valores_unicos_i1'] = [
                {'label': 'Despacho total', 'valor': _zero_or_format(fila_total_i1[1])},
                {'label': 'Despacho completo', 'valor': _zero_or_format(fila_total_i1[2])},
                {'label': 'Despacho parcial', 'valor': _zero_or_format(fila_total_i1[3])},
                {'label': 'Lugar - Centro de salud', 'valor': _zero_or_format(fila_total_i1[4])},
                {'label': 'Lugar - Domicilio', 'valor': _zero_or_format(fila_total_i1[5])},
                {'label': 'Prescripciones emitidas', 'valor': _zero_or_format(fila_total_i1[6])},
                {'label': 'Prescripciones rechazadas', 'valor': _zero_or_format(fila_total_i1[7])},
                {'label': 'Coordinación territorial - Centro de salud', 'valor': _zero_or_format(fila_total_i1[8])},
                {'label': 'Coordinación territorial - Domicilio', 'valor': _zero_or_format(fila_total_i1[9])},
                {'label': 'Recetas con oportunidad', 'valor': _zero_or_format(fila_total_i1[10])},
                {'label': 'Cardiovascular - Completo y oportuno', 'valor': _zero_or_format(fila_total_i1[11])},
                {'label': 'Cardiovascular - Despacho completo', 'valor': _zero_or_format(fila_total_i1[12])},
                {'label': 'Cardiovascular - Despacho parcial', 'valor': _zero_or_format(fila_total_i1[13])},
                {'label': 'Cardiovascular - Emitidas', 'valor': _zero_or_format(fila_total_i1[14])},
                {'label': 'Cardiovascular - Rechazadas', 'valor': _zero_or_format(fila_total_i1[15])},
                {'label': 'Urgencia - Recetas despachadas', 'valor': _zero_or_format(fila_total_i1[16])},
                {'label': 'Urgencia - Prescripciones despachadas', 'valor': _zero_or_format(fila_total_i1[17])},
            ]
        seccion['tablas'] = [tabla]


def _reemplazar_tabla_a04_j(sections, rows):
    seccion = next(
        (
            item for item in sections
            if _normalized_text(item['titulo']).startswith('SECCION J:')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION J:')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    profesionales = [
        ('Médico/a', 3),
        ('Odontólogo', 4),
        ('Enfermera/o', 5),
        ('Matrona/ón', 6),
        ('Nutricionista', 7),
        ('Técnico en Enfermería', 8),
        ('Trabajador Social', 9),
        ('Psicólogo', 10),
        ('Químico Farmacéutico', 11),
        ('Otros', 12),
    ]
    filas = []
    for row in rows[inicio + 3:fin]:
        tipo = _texto_celda(row, 0)
        tipo_normalizado = _normalized_text(tipo)
        if tipo_normalizado not in {'TERRESTRE', 'AEREA', 'MARITIMA'}:
            continue
        profesionales_valores = [
            {'profesional': label, 'valor': _zero_or_format(row[column]) if column < len(row) else '0'}
            for label, column in profesionales
        ]
        filas.append({
            'tipo_control': tipo.title(),
            'ronda': tipo.title(),
            'n_rondas': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'compra_servicio': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'profesionales': profesionales_valores,
            'sin_sexo': True,
            'rango_etario': 'Sin desglose etario',
            'total': '0',
            'total_rango': '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Rondas por tipo y profesional',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_j': True,
    }]


def _reemplazar_tabla_a04_k(sections, rows):
    seccion = next(
        (
            item for item in sections
            if _normalized_text(item['titulo']).startswith('SECCION K')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION K')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    filas_unicas = []
    for row in rows[inicio + 4:fin]:
        tipo = _texto_celda(row, 0)
        if not tipo:
            continue
        ambos = _number(row[1]) if 1 < len(row) else None
        hombres = _number(row[2]) if 2 < len(row) else None
        mujeres = _number(row[3]) if 3 < len(row) else None
        for column in range(4, 40, 2):
            rango = _texto_celda(rows[inicio + 2], column)
            if not rango:
                continue
            masculino = _number(row[column]) if column < len(row) else None
            femenino = _number(row[column + 1]) if column + 1 < len(row) else None
            filas.append({
                'tipo_control': tipo,
                'profesional': '',
                'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                'rango_etario': rango,
                'total_rango': _format_number(
                    (masculino or Decimal('0')) + (femenino or Decimal('0'))
                ),
                'tiene_desglose_sexo_etario': True,
                'masculino_rango': _zero_or_format(row[column]) if column < len(row) else '0',
                'femenino_rango': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                'masculino_total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'femenino_total': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'gestantes': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'sename': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'mejor_ninez': _zero_or_format(row[43]) if 43 < len(row) else '0',
            })
        filas_unicas.append({
            'tipo_control': tipo,
            'beneficiarios': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'gestantes': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'sename': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[43]) if 43 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Clasificación de consulta nutricional',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': filas_unicas,
        'es_seccion_k': True,
    }]


def _reemplazar_tabla_a04_l(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION L')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION L')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    filas_unicas = []
    grupo = ''
    for row in rows[inicio + 3:fin]:
        grupo_texto = _texto_celda(row, 0)
        detalle = _texto_celda(row, 1)
        if grupo_texto:
            grupo_normalizado = _normalized_text(grupo_texto)
            if grupo_normalizado.startswith('CONSULTA DE LACTANCIA POR PROFESIONAL'):
                grupo = 'Consulta de Lactancia por profesional'
            elif grupo_normalizado.startswith('CONSEJERIA'):
                grupo = 'Consejería de Lactancia'
            elif grupo_normalizado.startswith('CONSULTA DE LACTANCIA'):
                grupo = 'Consulta de Lactancia'
        if not detalle:
            continue
        nombre = detalle
        total = _zero_or_format(row[2]) if 2 < len(row) else '0'
        rangos = []
        for column, label in (
            (3, 'De 0 a 29 días'),
            (4, 'De 1 mes a 2 meses 29 días'),
            (5, 'De 3 meses a 5 meses 29 días'),
            (6, 'De 6 meses a 11 meses 29 días'),
            (7, 'De 1 a 2 años'),
        ):
            rangos.append({
                'rango_etario': label,
                'valor': _zero_or_format(row[column]) if column < len(row) else '0',
            })
        filas.append({
            'tipo_control': grupo,
            'nombre': nombre,
            'profesional': detalle,
            'total': total,
            'rango_etario': 'Sin desglose etario',
            'total_rango': total,
            'sin_sexo': True,
            'rangos': rangos,
            'gestantes': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'migrantes': _zero_or_format(row[10]) if 10 < len(row) else '0',
        })
        filas_unicas.append({
            'tipo_control': grupo,
            'nombre': nombre,
            'total': total,
            'gestantes': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'migrantes': _zero_or_format(row[10]) if 10 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Tipos de consulta',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': filas_unicas,
        'es_seccion_l': True,
    }]


def _reemplazar_tabla_a04_m(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION M')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION M')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 6),
        ('5 - 9 años', 8),
        ('10 - 14 años', 10),
        ('15 - 19 años', 12),
        ('20 - 24 años', 14),
        ('25 - 29 años', 16),
        ('30 - 34 años', 18),
        ('35 - 39 años', 20),
        ('40 - 44 años', 22),
        ('45 - 49 años', 24),
        ('50 - 54 años', 26),
        ('55 - 59 años', 28),
        ('60 - 64 años', 30),
        ('65 - 69 años', 32),
        ('70 - 74 años', 34),
        ('75 - 79 años', 36),
        ('80 y más años', 38),
    ]
    filas = []
    profesional_actual = ''
    for row in rows[inicio + 4:fin]:
        profesional = _texto_celda(row, 0)
        if profesional:
            profesional_actual = profesional
        tipo = _texto_celda(row, 1)
        if not tipo:
            continue
        rangos_fila = []
        for label, column in rangos:
            rangos_fila.append({
                'rango_etario': label,
                'masculino': _zero_or_format(row[column]) if column < len(row) else '0',
                'femenino': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
            })
        filas.append({
            'tipo_control': tipo,
            'profesional': profesional_actual,
            'tipo_atencion': tipo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'migrantes': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'rangos': rangos_fila,
            'rango_etario': 'Sin desglose etario',
            'sin_sexo': False,
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones ambulatorias por el programa Tuberculosis',
        'filas': filas,
        'total_ambos': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_hombres': _format_number(sum(
            (_number(fila['hombres']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_mujeres': _format_number(sum(
            (_number(fila['mujeres']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_pueblos': _format_number(sum(
            (_number(fila['pueblos_originarios']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_migrantes': _format_number(sum(
            (_number(fila['migrantes']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_m': True,
    }]


def _reemplazar_tabla_a05_c2(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C2')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION C2')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('Menos de 15 años', 4),
        ('15 - 19 años', 5),
        ('20 - 24 años', 6),
        ('25 - 29 años', 7),
        ('30 - 34 años', 8),
        ('35 - 39 años', 9),
        ('40 - 44 años', 10),
        ('45 - 49 años', 11),
        ('50 - 54 años', 12),
        ('55 - 59 años', 13),
        ('60 - 64 años', 14),
        ('65 - 69 años', 15),
        ('70 y más años', 16),
    ]
    parsed_rows = []
    metodo_actual = ''
    for row in rows[inicio + 3:fin]:
        metodo = _texto_celda(row, 0)
        submetodo = _texto_celda(row, 1)
        if metodo:
            metodo_actual = metodo
        nombre = submetodo if submetodo else metodo_actual
        if not nombre:
            continue
        if nombre.upper().startswith('TOTAL'):
            continue
        parsed_rows.append({
            'tipo_control': metodo_actual,
            'metodo': nombre,
            'tipo_rowspan': (
                7 if metodo_actual == 'Hormonal'
                else 2 if _normalized_text(metodo_actual).startswith((
                    'SOLO PRESERVATIVO',
                    'ESTERILIZACION QUIRURGICA',
                    'PRESERVATIVO/PRACTICA SEXUAL SEGURA',
                    'LUBRICANTES',
                ))
                else 1
            ),
            'sexo': (
                submetodo
                if metodo_actual != 'Hormonal'
                and submetodo in {'Mujer', 'Hombres', 'Hombre', 'Mujeres'}
                else ''
            ),
            'row': row,
            'rangos': [
                {
                    'rango_etario': label,
                    'valor': _zero_or_format(row[column]) if column < len(row) else '0',
                }
                for label, column in rangos
            ],
            'pueblos_originarios': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'migrantes': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Egresos de programa de regulación de fertilidad y salud sexual',
        'filas': parsed_rows,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_c2': True,
    }]


def _reemplazar_tabla_a05_c1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION C1')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('Menos de 15 años', 4),
        ('15 - 19 años', 5),
        ('20 - 24 años', 6),
        ('25 - 29 años', 7),
        ('30 - 34 años', 8),
        ('35 - 39 años', 9),
        ('40 - 44 años', 10),
        ('45 - 49 años', 11),
        ('50 - 54 años', 12),
        ('55 - 59 años', 13),
        ('60 - 64 años', 14),
        ('65 - 69 años', 15),
        ('70 y más años', 16),
    ]
    filas = []
    metodo_actual = ''
    for row in rows[inicio + 3:fin]:
        metodo = _texto_celda(row, 0)
        sexo = _texto_celda(row, 1)
        if metodo:
            metodo_actual = metodo
        if not sexo:
            sexo = ''
        if not (metodo or sexo):
            continue
        nombre = sexo if sexo else metodo_actual
        if not nombre:
            continue
        filas.append({
            'tipo_control': metodo_actual,
            'metodo': metodo_actual,
            'sexo': sexo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'valor': _zero_or_format(row[column]) if column < len(row) else '0',
                }
                for label, column in rangos
            ],
            'espacios_amigables': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'migrantes_menor_20': _zero_or_format(row[18]) if 18 < len(row) else '0',
            'migrantes_mayores_20': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'identidad_trans_masculino': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'identidad_trans_femenino': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'identidad_no_binario': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'personas_discapacidad': _zero_or_format(row[23]) if 23 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos a salud sexual',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_c1': True,
    }]


def _reemplazar_tabla_a05_f(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F:')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION F:')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 5:fin]:
        categoria = _texto_celda(row, 0)
        if not categoria:
            continue
        entradas = []
        for label, column in (
            ('Menos de 7 meses', 6),
            ('7 - 11 meses', 8),
            ('12 - 17 meses', 10),
            ('18 - 23 meses', 12),
            ('24 - 47 meses', 14),
            ('48 - 59 meses', 16),
        ):
            excel_h = column
            excel_m = column + 1
            tuple_h = excel_h - 1
            tuple_m = excel_m - 1
            entradas.append({
                'rango_etario': label,
                'hombres': _zero_or_format(row[tuple_h]) if tuple_h < len(row) else '0',
                'mujeres': _zero_or_format(row[tuple_m]) if tuple_m < len(row) else '0',
            })
        egresos = {
            'cumplimiento_sala': _zero_or_format(row[30]) if 30 < len(row) else '0',
            'servicio_itinerante': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'atencion_domiciliaria': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'derivacion_especialidad': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'otros': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'inasistente': _zero_or_format(row[46]) if 46 < len(row) else '0',
        }
        egresos_modalidades = [
            {
                'modalidad': 'Cumplimiento de tratamiento Sala de Estimulación',
                'rangos': [
                    {'rango_etario': 'Menos de 7 meses', 'hombres': _zero_or_format(row[29]) if 29 < len(row) else '0', 'mujeres': _zero_or_format(row[30]) if 30 < len(row) else '0'},
                    {'rango_etario': '7 - 11 meses', 'hombres': _zero_or_format(row[31]) if 31 < len(row) else '0', 'mujeres': _zero_or_format(row[32]) if 32 < len(row) else '0'},
                    {'rango_etario': '12 - 17 meses', 'hombres': _zero_or_format(row[33]) if 33 < len(row) else '0', 'mujeres': _zero_or_format(row[34]) if 34 < len(row) else '0'},
                    {'rango_etario': '18 - 23 meses', 'hombres': _zero_or_format(row[35]) if 35 < len(row) else '0', 'mujeres': _zero_or_format(row[36]) if 36 < len(row) else '0'},
                    {'rango_etario': '24 - 47 meses', 'hombres': _zero_or_format(row[37]) if 37 < len(row) else '0', 'mujeres': _zero_or_format(row[38]) if 38 < len(row) else '0'},
                    {'rango_etario': '48 - 59 meses', 'hombres': _zero_or_format(row[39]) if 39 < len(row) else '0', 'mujeres': _zero_or_format(row[40]) if 40 < len(row) else '0'},
                ],
            },
            {
                'modalidad': 'Servicio Itinerante',
                'rangos': [
                    {'rango_etario': 'Total', 'hombres': _zero_or_format(row[42]) if 42 < len(row) else '0', 'mujeres': '0'},
                ],
            },
            {
                'modalidad': 'Atención Domiciliaria',
                'rangos': [
                    {'rango_etario': 'Total', 'hombres': _zero_or_format(row[43]) if 43 < len(row) else '0', 'mujeres': '0'},
                ],
            },
            {
                'modalidad': 'Derivación a Especialidad',
                'rangos': [
                    {'rango_etario': 'Total', 'hombres': _zero_or_format(row[44]) if 44 < len(row) else '0', 'mujeres': '0'},
                ],
            },
            {
                'modalidad': 'Otros',
                'rangos': [
                    {'rango_etario': 'Total', 'hombres': _zero_or_format(row[45]) if 45 < len(row) else '0', 'mujeres': '0'},
                ],
            },
            {
                'modalidad': 'Inasistente',
                'rangos': [
                    {'rango_etario': 'Total', 'hombres': _zero_or_format(row[46]) if 46 < len(row) else '0', 'mujeres': '0'},
                ],
            },
        ]
        filas.append({
            'tipo_control': categoria,
            'categoria': categoria,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'entradas': entradas,
            'egresos': egresos,
            'egresos_modalidades': egresos_modalidades,
            'pueblos_originarios': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'migrantes': _zero_or_format(row[48]) if 48 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[49]) if 49 < len(row) else '0',
            'snpe': _zero_or_format(row[49]) if 49 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos y egresos a sala de estimulación, servicio itinerante y atención domiciliaria',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_f05': True,
    }]


def _reemplazar_tabla_a05_d_e(sections, rows):
    for codigo in ('D', 'E'):
        seccion = next(
            (item for item in sections if _normalized_text(item['titulo']).startswith(f'SECCION {codigo}')),
            None,
        )
        if seccion is None:
            continue
        inicio = next(
            (
                index for index, row in enumerate(rows)
                if row and _normalized_text(row[0]).startswith(f'SECCION {codigo}')
            ),
            None,
        )
        if inicio is None:
            continue
        fin = next(
            (
                index for index in range(inicio + 1, len(rows))
                if rows[index] and _es_titulo_seccion(rows[index][0])
            ),
            len(rows),
        )
        filas = []
        if codigo == 'D':
            for row in rows[inicio + 2:fin]:
                concepto = _texto_celda(row, 0)
                if not concepto:
                    continue
                filas.append({
                    'tipo_control': concepto,
                    'concepto': concepto,
                    'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    'trans_masculino': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'personas_discapacidad': _zero_or_format(row[3]) if 3 < len(row) else '0',
                })
            seccion['tablas'] = [{
                'titulo': 'Ingresos al programa de control de climaterio',
                'filas': filas,
                'desglose_demografico': [],
                'columnas_adicionales': [],
                'filas_adicionales': [],
                'es_seccion_d05': True,
            }]
        else:
            for row in rows[inicio + 2:fin]:
                edad = _texto_celda(row, 0)
                if not edad:
                    continue
                filas.append({
                    'tipo_control': edad,
                    'edad': edad,
                    'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'ninos': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'ninas': _zero_or_format(row[4]) if 4 < len(row) else '0',
                })
            seccion['tablas'] = [{
                'titulo': 'Ingresos a control de salud de recién nacidos',
                'filas': filas,
                'desglose_demografico': [],
                'columnas_adicionales': [],
                'filas_adicionales': [],
                'es_seccion_e05': True,
            }]


def _reemplazar_tabla_a05_f1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION F.1')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 4:fin]:
        categoria = _texto_celda(row, 0)
        if not categoria:
            continue
        sala = []
        for label, male_col, female_col in (
            ('Menos de 7 meses', 5, 6),
            ('7 - 11 meses', 7, 8),
            ('12 - 17 meses', 9, 10),
            ('18 - 23 meses', 11, 12),
            ('24 - 47 meses', 13, 14),
            ('48 - 59 meses', 15, 16),
        ):
            sala.append({
                'rango_etario': label,
                'hombres': _zero_or_format(row[male_col]) if male_col < len(row) else '0',
                'mujeres': _zero_or_format(row[female_col]) if female_col < len(row) else '0',
            })
        filas.append({
            'tipo_control': categoria,
            'categoria': categoria,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'sala_estimulacion': sala,
            'servicio_itinerante': [
                {'rango_etario': '0 - 11 meses', 'hombres': _zero_or_format(row[17]) if 17 < len(row) else '0', 'mujeres': _zero_or_format(row[18]) if 18 < len(row) else '0'},
                {'rango_etario': '12 - 23 meses', 'hombres': _zero_or_format(row[19]) if 19 < len(row) else '0', 'mujeres': _zero_or_format(row[20]) if 20 < len(row) else '0'},
                {'rango_etario': '24 - 59 meses', 'hombres': _zero_or_format(row[21]) if 21 < len(row) else '0', 'mujeres': _zero_or_format(row[22]) if 22 < len(row) else '0'},
            ],
            'atencion_domiciliaria': [
                {'rango_etario': '0 - 11 meses', 'hombres': _zero_or_format(row[23]) if 23 < len(row) else '0', 'mujeres': _zero_or_format(row[24]) if 24 < len(row) else '0'},
                {'rango_etario': '12 - 23 meses', 'hombres': _zero_or_format(row[25]) if 25 < len(row) else '0', 'mujeres': _zero_or_format(row[26]) if 26 < len(row) else '0'},
                {'rango_etario': '24 - 59 meses', 'hombres': _zero_or_format(row[27]) if 27 < len(row) else '0', 'mujeres': _zero_or_format(row[28]) if 28 < len(row) else '0'},
            ],
            'egresos': [
                {'motivo': 'Cumplimiento de tratamiento', 'hombres': _zero_or_format(row[29]) if 29 < len(row) else '0', 'mujeres': '0'},
                {'motivo': 'Derivación a Especialidad', 'hombres': _zero_or_format(row[30]) if 30 < len(row) else '0', 'mujeres': '0'},
                {'motivo': 'Otros', 'hombres': _zero_or_format(row[31]) if 31 < len(row) else '0', 'mujeres': '0'},
                {'motivo': 'Inasistente', 'hombres': _zero_or_format(row[32]) if 32 < len(row) else '0', 'mujeres': '0'},
                {'motivo': 'Recuperado', 'hombres': _zero_or_format(row[33]) if 33 < len(row) else '0', 'mujeres': '0'},
                {'motivo': 'No Recuperado', 'hombres': _zero_or_format(row[34]) if 34 < len(row) else '0', 'mujeres': '0'},
            ],
            'pueblos_originarios': _zero_or_format(row[35]) if 35 < len(row) else '0',
            'migrantes': _zero_or_format(row[36]) if 36 < len(row) else '0',
            'snpe': _zero_or_format(row[37]) if 37 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Reingresos y egresos por segunda vez',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_f1': True,
    }]


def _reemplazar_tabla_a05_h(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION H')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION H')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('15 - 19 años', 6),
        ('20 - 24 años', 8),
        ('25 - 29 años', 10),
        ('30 - 34 años', 12),
        ('35 - 39 años', 14),
        ('40 - 44 años', 16),
        ('45 - 49 años', 18),
        ('50 - 54 años', 20),
        ('55 - 59 años', 22),
        ('60 - 64 años', 24),
        ('65 - 69 años', 26),
        ('70 - 74 años', 28),
        ('75 - 79 años', 30),
        ('80 y más años', 32),
    ]
    filas = []
    grupo = ''
    for row in rows[inicio + 4:fin]:
        concepto = _texto_celda(row, 1) if not _texto_celda(row, 0) else _texto_celda(row, 0)
        programa = _texto_celda(row, 1) if _texto_celda(row, 0) and _texto_celda(row, 1) else ''
        if programa:
            concepto = programa
        elif not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'pueblos_originarios': _zero_or_format(row[33]) if 33 < len(row) else '0',
            'migrantes': _zero_or_format(row[34]) if 34 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos al programa de salud cardiovascular',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_h05': True,
    }]


def _reemplazar_tabla_a05_i(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION I')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION I')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('15 - 19 años', 6),
        ('20 - 24 años', 8),
        ('25 - 29 años', 10),
        ('30 - 34 años', 12),
        ('35 - 39 años', 14),
        ('40 - 44 años', 16),
        ('45 - 49 años', 18),
        ('50 - 54 años', 20),
        ('55 - 59 años', 22),
        ('60 - 64 años', 24),
        ('65 - 69 años', 26),
        ('70 - 74 años', 28),
        ('75 - 79 años', 30),
        ('80 y más años', 32),
    ]
    filas = []
    for row in rows[inicio + 4:fin]:
        concepto = _texto_celda(row, 1) if not _texto_celda(row, 0) else _texto_celda(row, 0)
        programa = _texto_celda(row, 1) if _texto_celda(row, 0) and _texto_celda(row, 1) else ''
        if programa:
            concepto = programa
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'abandono': _zero_or_format(row[33]) if 33 < len(row) else '0',
            'traslado': _zero_or_format(row[34]) if 34 < len(row) else '0',
            'fallecimiento': _zero_or_format(row[35]) if 35 < len(row) else '0',
            'no_cumple': _zero_or_format(row[36]) if 36 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[37]) if 37 < len(row) else '0',
            'migrantes': _zero_or_format(row[38]) if 38 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Egresos del programa de salud cardiovascular',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_i05': True,
    }]


def _reemplazar_tabla_a05_g(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION G')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION G')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    rangos = [('0 - 4 años', 6), ('5 - 9 años', 8), ('10 - 14 años', 10), ('15 - 19 años', 12)]
    for row in rows[inicio + 4:fin]:
        naneas = _texto_celda(row, 0)
        if not naneas:
            continue
        filas.append({
            'tipo_control': naneas,
            'naneas': naneas,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })
    seccion['tablas'] = [{
        'titulo': 'NANEAS',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_g05': True,
    }]


def _reemplazar_tabla_a05_j(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION J')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION J')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 6),
        ('5 - 9 años', 8),
        ('10 - 14 años', 10),
        ('15 - 19 años', 12),
        ('20 - 24 años', 14),
        ('25 - 29 años', 16),
        ('30 - 34 años', 18),
        ('35 - 39 años', 20),
        ('40 - 44 años', 22),
        ('45 - 49 años', 24),
        ('50 - 54 años', 26),
        ('55 - 59 años', 28),
        ('60 - 64 años', 30),
        ('65 - 69 años', 32),
        ('70 - 74 años', 34),
        ('75 - 79 años', 36),
        ('80 y más años', 38),
    ]
    filas = []
    dependencia_actual = ''
    for row in rows[inicio + 4:fin]:
        dependencia = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        if dependencia:
            dependencia_actual = dependencia
        dependencia_categoria = dependencia or dependencia_actual
        if not dependencia and not subtipo:
            continue
        filas.append({
            'tipo_control': dependencia_categoria or subtipo,
            'categoria': dependencia_categoria,
            'nombre': subtipo or dependencia,
            'subcategoria': subtipo or '',
            'subtipo': subtipo or '',
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'altas': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'abandono_traslado': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'fallecimiento': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos y egresos al programa de dependencia',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_j05': True,
    }]


def _reemplazar_tabla_a05_l(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION L')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION L')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('65 - 69 años', 5),
        ('70 - 74 años', 7),
        ('75 - 79 años', 9),
        ('80 y más años', 11),
    ]
    filas = []
    grupo = ''
    for row in rows[inicio + 2:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        if principal:
            grupo = principal
        if not subtipo:
            continue
        if _normalized_text(subtipo) in {'SUBTOTAL', 'TOTAL'}:
            continue
        filas.append({
            'tipo_control': grupo,
            'subtipo': subtipo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'abandono': _zero_or_format(row[13]) if 13 < len(row) else '0',
            'traslado': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'fallecimiento': _zero_or_format(row[15]) if 15 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'migrantes': _zero_or_format(row[17]) if 17 < len(row) else '0',
        })
    conteos_por_tipo = {}
    for fila in filas:
        conteos_por_tipo[fila['tipo_control']] = conteos_por_tipo.get(fila['tipo_control'], 0) + 1
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos_por_tipo[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Egresos del programa del adulto mayor',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_l05': True,
    }]


def _reemplazar_tabla_a05_m(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION M')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION M')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('60 - 64 años', 5),
        ('65 - 69 años', 7),
        ('70 - 74 años', 9),
        ('75 - 79 años', 11),
        ('80 y más años', 13),
    ]
    filas = []
    grupo = ''
    for row in rows[inicio + 2:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        if principal:
            grupo = principal
        if not subtipo:
            continue
        normalized_subtipo = _normalized_text(subtipo)
        if normalized_subtipo in {'SUBTOTAL', 'TOTAL'} or normalized_subtipo.startswith('LOS PACIENTES'):
            continue
        filas.append({
            'tipo_control': grupo,
            'subtipo': subtipo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'pueblos_originarios': _zero_or_format(row[15]) if 15 < len(row) else '0',
            'migrantes': _zero_or_format(row[16]) if 16 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos y egresos del programa más adultos mayores autovalentes',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_m05': True,
    }]


def _reemplazar_tabla_a05_n(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION N')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION N')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 19 años', 11),
        ('20 - 24 años', 13),
        ('25 - 29 años', 15),
        ('30 - 34 años', 17),
        ('35 - 39 años', 19),
        ('40 - 44 años', 21),
        ('45 - 49 años', 23),
        ('50 - 54 años', 25),
        ('55 - 59 años', 27),
        ('60 - 64 años', 29),
        ('65 - 69 años', 31),
        ('70 - 74 años', 33),
        ('75 - 79 años', 35),
        ('80 y más años', 37),
    ]
    filas_factores = []
    filas_diagnosticos = []
    bloque = ''
    grupo = ''
    for row in rows[inicio + 3:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        normalized_principal = _normalized_text(principal)
        if normalized_principal == 'FACTORES DE RIESGO Y CONDICIONANTES DE LA SALUD MENTAL':
            bloque = 'factores'
            continue
        if normalized_principal == 'PERSONAS CON DIAGNOSTICOS DE TRASTORNOS MENTALES':
            bloque = 'diagnosticos'
            continue
        if principal:
            grupo = principal
        nombre = subtipo or principal
        if not nombre:
            continue
        if normalized_principal in {'INGRESOS AL PROGRAMA', 'MOTIVO DE INGRESO'}:
            continue
        fila = {
            'tipo_control': grupo,
            'categoria': nombre,
            'subtipo': subtipo or '',
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'gestantes': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'madre_menor_5': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'pueblos_hombres': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'pueblos_mujeres': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'sename': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'snpe': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'migrantes_hombres': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'migrantes_mujeres': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[48]) if 48 < len(row) else '0',
            'espacios_amigables': _zero_or_format(row[49]) if 49 < len(row) else '0',
        }
        if bloque == 'factores':
            filas_factores.append(fila)
        elif bloque == 'diagnosticos':
            filas_diagnosticos.append(fila)
    seccion['tablas'] = [{
        'titulo': 'Factores de riesgo y condicionantes de la salud mental',
        'filas': filas_factores,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_n05_factores': True,
    }, {
        'titulo': 'Personas con diagnósticos de trastornos mentales',
        'filas': filas_diagnosticos,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_n05_diagnosticos': True,
    }]


def _reemplazar_tabla_a05_r(sections, rows):
    seccion = next(
        (
            item for item in sections
            if re.search(r'\bR\b', _normalized_text(item['titulo']))
            and _normalized_text(item['titulo']).startswith('SECCION')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and re.search(r'\bSECCION\s+R\b', _normalized_text(row[0]))
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('Menor de 6 meses', 5), ('6 - 11 meses', 7), ('12 - 24 meses', 9),
        ('3 - 4 años', 11), ('5 - 9 años', 13), ('10 - 14 años', 15),
        ('15 - 19 años', 17), ('20 - 24 años', 19), ('25 - 29 años', 21),
        ('30 - 34 años', 23), ('35 - 39 años', 25), ('40 - 44 años', 27),
        ('45 - 49 años', 29), ('50 - 54 años', 31), ('55 - 59 años', 33),
        ('60 - 64 años', 35), ('65 - 69 años', 37), ('70 - 74 años', 39),
        ('75 y más años', 41),
    ]
    filas = []
    condicion = ''
    conteos = {}
    for row in rows[inicio + 4:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        if principal:
            condicion = principal
        if not subtipo:
            subtipo = principal
        if not subtipo or _normalized_text(subtipo).startswith(('TOTAL', 'SUBTOTAL')):
            continue
        filas.append({
            'tipo_control': condicion,
            'subtipo': subtipo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'egresos_total': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'pueblos_originarios': '0',
            'migrantes': '0',
            'sename': '0',
            'snpe': '0',
        })
    for fila in filas:
        conteos[fila['tipo_control']] = conteos.get(fila['tipo_control'], 0) + 1
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Ingresos y egresos VIH/SIDA',
        'filas': [],
        'filas_r': filas,
        'rangos_r': rangos,
        'es_seccion_r': True,
    }]


def _reemplazar_tabla_a05_qx(sections, rows, codigo):
    """Tablas REM-A05 Q-X: conserva rangos etarios, sexo y columnas adicionales del XLSM."""
    if codigo in {'Q', 'R', 'V', 'W', 'X'}:
        return
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith(f'SECCION {codigo}')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith(f'SECCION {codigo}')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    specs = {
        'Q': {
            'start': inicio + 4,
            'ranges': [
                (f'{age} años', male, male + 1)
                for age, male in (
                    ('0 - 4', 5), ('5 - 9', 7), ('10 - 14', 9), ('15 - 19', 11),
                    ('20 - 24', 13), ('25 - 29', 15), ('30 - 34', 17), ('35 - 39', 19),
                    ('40 - 44', 21), ('45 - 49', 23), ('50 - 54', 25), ('55 - 59', 27),
                    ('60 - 64', 29), ('65 - 69', 31), ('70 - 74', 33), ('75 - 79', 35),
                    ('80 y más', 37),
                )
            ],
            'extras': [('egresos_total', 'Egresos', 39)],
        },
        'R': {
            'start': inicio + 4,
            'ranges': [
                (label, male, male + 1)
                for label, male in (
                    ('Menor de 6 meses', 5), ('6 - 11 meses', 7), ('12 - 24 meses', 9),
                    ('3 - 4 años', 11), ('5 - 9 años', 13), ('10 - 14 años', 15),
                    ('15 - 19 años', 17), ('20 - 24 años', 19), ('25 - 29 años', 21),
                    ('30 - 34 años', 23), ('35 - 39 años', 25), ('40 - 44 años', 27),
                    ('45 - 49 años', 29), ('50 - 54 años', 31), ('55 - 59 años', 33),
                    ('60 - 64 años', 35), ('65 - 69 años', 37),
                    ('70 - 74 años', 39),
                )
            ],
            'extras': [],
        },
        'S': {
            'start': inicio + 4,
            'ranges': [
                (label, male, male + 1)
                for label, male in (
                    ('15 - 19 años', 5), ('20 - 24 años', 7), ('25 - 29 años', 9),
                    ('30 - 34 años', 11), ('35 - 39 años', 13), ('40 - 44 años', 15),
                    ('45 - 49 años', 17), ('50 - 54 años', 19), ('55 - 59 años', 21),
                    ('60 - 64 años', 23), ('65 - 69 años', 25), ('70 - 74 años', 27),
                    ('75 - 79 años', 29), ('80 y más años', 31),
                )
            ],
            'extras': [
                ('trans_masculino', 'Trans Masculino', 33),
                ('trans_femenino', 'Trans Femenino', 34),
                ('pueblos_originarios', 'Pueblos Originarios', 35),
                ('migrantes', 'Migrantes', 36),
            ],
        },
        'T': {
            'start': inicio + 4,
            'ranges': [
                (label, male, male + 1)
                for label, male in (
                    ('0 - 4 años', 4), ('5 - 9 años', 6), ('10 - 14 años', 8),
                    ('15 - 19 años', 10), ('20 - 24 años', 12),
                )
            ],
            'extras': [
                ('aumento_funcionalidad', 'Aumento de funcionalidad familiar', 14),
                ('cumple_plan', 'Cumple 70% del plan', 15),
                ('alta_clinica', 'Alta clínica', 16),
                ('pueblos_originarios', 'Pueblos Originarios', 17),
                ('migrantes', 'Migrantes', 18),
                ('trans_masculino', 'Trans Masculino', 19),
                ('trans_femenino', 'Trans Femenino', 20),
            ],
        },
        'U': {
            'start': inicio + 4,
            'ranges': [
                (label, male, male + 1)
                for label, male in (
                    ('15 - 19 años', 5), ('20 - 24 años', 7), ('25 - 29 años', 9),
                    ('30 - 34 años', 11), ('35 - 39 años', 13), ('40 - 44 años', 15),
                    ('45 - 49 años', 17), ('50 - 54 años', 19), ('55 - 59 años', 21),
                    ('60 - 64 años', 23), ('65 - 69 años', 25), ('70 - 74 años', 27),
                    ('75 - 79 años', 29), ('80 y más años', 31),
                )
            ],
            'extras': [
                ('pueblos_originarios', 'Pueblos Originarios', 33),
                ('migrantes', 'Migrantes', 34),
                ('dupla', 'Dupla médico/no médico', 35),
                ('medico', 'Médico', 36),
                ('profesional_no_medico', 'Profesional no médico', 37),
                ('domicilio', 'Realizado en domicilio', 38),
            ],
        },
        'V': {
            'start': inicio + 4,
            'ranges': [
                (label, male, male + 1)
                for label, male in (
                    ('0 - 4 años', 4), ('5 - 9 años', 6), ('10 - 14 años', 8),
                    ('15 - 19 años', 10), ('20 - 24 años', 12), ('25 - 29 años', 14),
                    ('30 - 34 años', 16), ('35 - 39 años', 18), ('40 - 44 años', 20),
                    ('45 - 49 años', 22), ('50 - 54 años', 24), ('55 - 59 años', 26),
                    ('60 - 64 años', 28), ('65 - 69 años', 30), ('70 - 74 años', 32),
                    ('75 - 79 años', 34), ('80 y más años', 36),
                )
            ],
            'extras': [
                ('rehabilitacion_nna', 'Rehabilitación NNA', 38),
                ('rehabilitacion_rbc', 'Rehabilitación RBC', 39),
            ],
        },
        'W': {
            'start': inicio + 5,
            'ranges': [
                ('3 - 9 años', 2, 3),
                ('10 - 17 años', 5, 6),
            ],
            'extras': [
                ('identidad_trans_masculino', 'Trans Masculino', 8),
                ('identidad_trans_femenino', 'Trans Femenino', 9),
                ('sename', 'SENAME', 10),
                ('snpe', 'Protección Niñez y adolescencia', 11),
            ],
        },
        'X': {
            'start': inicio + 4,
            'ranges': [
                ('3 - 9 años', 2, 2),
                ('10 - 17 años', 3, 3),
            ],
            'extras': [
                ('sename', 'SENAME', 4),
                ('snpe', 'Protección Niñez y adolescencia', 5),
            ],
        },
    }
    spec = specs[codigo]
    columnas = [
        {'key': 'total_ambos', 'label': 'Ambos Sexos', 'column': 2},
        {'key': 'total_hombres', 'label': 'Hombres', 'column': 3},
        {'key': 'total_mujeres', 'label': 'Mujeres', 'column': 4},
    ]
    for label, male, female in spec['ranges']:
        columnas.extend([
            {'key': f'rango_{len(columnas)}_h', 'label': f'{label} - H', 'column': male},
            {'key': f'rango_{len(columnas)}_m', 'label': f'{label} - M', 'column': female},
        ])
    columnas.extend(
        {'key': key, 'label': label, 'column': column}
        for key, label, column in spec['extras']
    )
    filas = []
    for row in rows[spec['start']:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        nombre = subtipo or principal
        if not nombre or _normalized_text(nombre).startswith(('TOTAL', 'SUBTOTAL')):
            continue
        if not any(_number(row[columna['column']]) is not None for columna in columnas):
            continue
        actividad = principal if subtipo else nombre
        valores = [
            _zero_or_format(row[columna['column']]) if columna['column'] < len(row) else '0'
            for columna in columnas
        ]
        rangos = []
        for label, male, female in spec['ranges']:
            rangos.append({
                'rango_etario': label,
                'hombres': _zero_or_format(row[male]) if male < len(row) else '0',
                'mujeres': _zero_or_format(row[female]) if female < len(row) else '0',
            })
        extras = [
            {'label': label, 'valor': _zero_or_format(row[column]) if column < len(row) else '0'}
            for key, label, column in spec['extras']
        ]
        filas.append({
            'tipo_control': actividad,
            'subtipo': subtipo or '',
            'actividad': actividad,
            'nombre': nombre,
            'valores': valores,
            'totales': valores[:3],
            'rangos': rangos,
            'extras': extras,
        })
    if not filas:
        return
    seccion['tablas'] = [{
        'titulo': seccion['titulo'],
        'filas': [],
        'filas_qx': filas,
        'columnas_qx': columnas,
        'es_seccion_qx': True,
    }]


def _reemplazar_tabla_a05_q(sections, rows):
    seccion = next(
        (
            item for item in sections
            if re.search(r'\bQ\b', _normalized_text(item['titulo']))
            and _normalized_text(item['titulo']).startswith('SECCION')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and re.search(r'\bSECCION\s+Q\b', _normalized_text(row[0]))
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5), ('5 - 9 años', 7), ('10 - 14 años', 9),
        ('15 - 19 años', 11), ('20 - 24 años', 13), ('25 - 29 años', 15),
        ('30 - 34 años', 17), ('35 - 39 años', 19), ('40 - 44 años', 21),
        ('45 - 49 años', 23), ('50 - 54 años', 25), ('55 - 59 años', 27),
        ('60 - 64 años', 29), ('65 - 69 años', 31), ('70 - 74 años', 33),
        ('75 - 79 años', 35), ('80 y más años', 37),
    ]
    filas = []
    condicion = ''
    for row in rows[inicio + 4:fin]:
        principal = _texto_celda(row, 0)
        subcondicion = _texto_celda(row, 1)
        if principal:
            condicion = principal
        if not subcondicion or _normalized_text(subcondicion).startswith(('TOTAL', 'SUBTOTAL')):
            continue
        filas.append({
            'tipo_control': condicion,
            'subtipo': subcondicion,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'egresos_total': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'egresos_por_alta': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'egresos_por_abandono': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'trans_masculino': '0',
            'pueblos_originarios': '0',
            'migrantes': '0',
            'sename': '0',
            'snpe': '0',
        })
    conteos = {}
    for fila in filas:
        conteos[fila['tipo_control']] = conteos.get(fila['tipo_control'], 0) + 1
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Infecciones de transmisión sexual',
        'filas': [],
        'filas_q': filas,
        'rangos_q': rangos,
        'es_seccion_q': True,
    }]


def _reemplazar_tabla_a05_vwx(sections, rows, codigo):
    seccion = next(
        (
            item for item in sections
            if re.search(rf'\b{codigo}\b', _normalized_text(item['titulo']))
            and _normalized_text(item['titulo']).startswith('SECCION')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and re.search(rf'\bSECCION\s+{codigo}\b', _normalized_text(row[0]))
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    if codigo == 'V':
        rangos = [
            ('0 - 4 años', 4), ('5 - 9 años', 6), ('10 - 14 años', 8),
            ('15 - 19 años', 10), ('20 - 24 años', 12), ('25 - 29 años', 14),
            ('30 - 34 años', 16), ('35 - 39 años', 18), ('40 - 44 años', 20),
            ('45 - 49 años', 22), ('50 - 54 años', 24), ('55 - 59 años', 26),
            ('60 - 64 años', 28), ('65 - 69 años', 30), ('70 - 74 años', 32),
            ('75 - 79 años', 34), ('80 y más años', 36),
        ]
        filas = []
        principal = ''
        conteos = {}
        padres = [
            'Ingresos persona con dependencia severa',
            'Ingreso Cuidador',
            'Egresos persona con dependencia',
            'Egreso Cuidador',
        ]
        for row in rows[inicio:fin]:
            principal_row = _texto_celda(row, 0)
            if principal_row:
                normalized_principal = _normalized_text(principal_row)
                if normalized_principal.startswith('INGRESOS PERSONA'):
                    principal = 'Ingresos persona con dependencia severa'
                    continue
                elif normalized_principal.startswith('INGRESO CUIDADOR'):
                    principal = 'Ingreso Cuidador'
                    continue
                elif normalized_principal.startswith('EGRESOS PERSONA'):
                    principal = 'Egresos persona con dependencia'
                    continue
                elif normalized_principal.startswith('EGRESO CUIDADOR'):
                    principal = 'Egreso Cuidador'
                    continue
            if not principal:
                continue
            nombre = principal_row
            normalized_nombre = _normalized_text(nombre)
            if normalized_nombre.startswith(('TIPO DE INGRESO', 'RANGO ETARIO', 'TOTAL', 'SECCION')):
                continue
            filas.append({
                'tipo_control': principal,
                'nombre': nombre,
                'subtipo': nombre,
                'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                'hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'rangos': [
                    {
                        'rango_etario': label,
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for label, column in rangos
                ],
                'rehabilitacion_nna': _zero_or_format(row[38]) if 38 < len(row) else '0',
                'rehabilitacion_rbc': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'rehabilitacion_ri': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'rehabilitacion_rr': _zero_or_format(row[41]) if 41 < len(row) else '0',
                'personas_discapacidad': _zero_or_format(row[42]) if 42 < len(row) else '0',
                'pueblos_originarios': _zero_or_format(row[43]) if 43 < len(row) else '0',
                'migrantes': _zero_or_format(row[44]) if 44 < len(row) else '0',
                'dupla_medico': '0',
                'medico': '0',
                'profesional_no_medico': '0',
                'realizado_domicilio': '0',
            })
        for fila in filas:
            conteos[fila['tipo_control']] = conteos.get(fila['tipo_control'], 0) + 1
        tipo_anterior = None
        for fila in filas:
            if fila['tipo_control'] != tipo_anterior:
                fila['mostrar_tipo_control'] = True
                fila['tipo_control_rowspan'] = conteos[fila['tipo_control']]
                tipo_anterior = fila['tipo_control']
            else:
                fila['mostrar_tipo_control'] = False
                fila['tipo_control_rowspan'] = 1
        seccion['tablas'] = [{
            'titulo': 'Atención domiciliaria para personas con dependencia severa',
            'filas': [],
            'filas_v': filas,
            'rangos': rangos,
            'es_seccion_v': True,
        }]
        return
    if codigo == 'W':
        filas = []
        for row in rows[inicio + 5:fin]:
            nombre = _texto_celda(row, 0)
            if not nombre or _normalized_text(nombre).startswith(('TOTAL', 'SECCION')):
                continue
            normalized = _normalized_text(nombre)
            if normalized.startswith('NUMERO DE NINOS'):
                continue
            filas.append({
                'tipo_control': nombre,
                'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                'rango_3_9_hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'rango_3_9_mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'rango_3_9_intersexual': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'rango_10_17_hombres': _zero_or_format(row[5]) if 5 < len(row) else '0',
                'rango_10_17_mujeres': _zero_or_format(row[6]) if 6 < len(row) else '0',
                'rango_10_17_intersexual': _zero_or_format(row[7]) if 7 < len(row) else '0',
                'trans_masculino': _zero_or_format(row[8]) if 8 < len(row) else '0',
                'trans_no_conforme': _zero_or_format(row[9]) if 9 < len(row) else '0',
                'sename': _zero_or_format(row[10]) if 10 < len(row) else '0',
                'snpe': _zero_or_format(row[11]) if 11 < len(row) else '0',
                'procedencia': {
                    'establecimiento': _zero_or_format(row[12]) if 12 < len(row) else '0',
                    'aps': _zero_or_format(row[13]) if 13 < len(row) else '0',
                    'especialidades': _zero_or_format(row[14]) if 14 < len(row) else '0',
                    'judicial': _zero_or_format(row[15]) if 15 < len(row) else '0',
                    'intersector': _zero_or_format(row[16]) if 16 < len(row) else '0',
                    'consulta_paig': _zero_or_format(row[17]) if 17 < len(row) else '0',
                },
                'acompanamiento': {
                    'padres': _zero_or_format(row[18]) if 18 < len(row) else '0',
                    'adulto_significativo': _zero_or_format(row[19]) if 19 < len(row) else '0',
                    'sin_acompanamiento': _zero_or_format(row[20]) if 20 < len(row) else '0',
                },
            })
        seccion['tablas'] = [{
            'titulo': 'Acompañamiento a la identidad de género',
            'filas': [],
            'filas_w': filas,
            'es_seccion_w': True,
        }]
        return
    if codigo == 'X':
        filas = []
        for row in rows[inicio + 4:fin]:
            ambito = _texto_celda(row, 0)
            if not ambito:
                continue
            filas.append({
                'tipo_control': ambito,
                'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
                'rango_3_9': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'rango_10_17': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'sename': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'snpe': _zero_or_format(row[5]) if 5 < len(row) else '0',
            })
        seccion['tablas'] = [{
            'titulo': 'Intervenciones por ámbito',
            'filas': [],
            'filas_x': filas,
            'es_seccion_x': True,
        }]


def _reemplazar_tabla_a05_p(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION P')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION P')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('5 - 9 años', 5),
        ('10 - 14 años', 7),
        ('15 - 19 años', 9),
        ('20 - 24 años', 11),
        ('25 - 29 años', 13),
        ('30 - 34 años', 15),
        ('35 - 39 años', 17),
        ('40 - 44 años', 19),
        ('45 - 49 años', 21),
        ('50 - 54 años', 23),
        ('55 - 59 años', 25),
        ('60 - 64 años', 27),
        ('65 - 69 años', 29),
        ('70 - 74 años', 31),
        ('75 - 79 años', 33),
        ('80 y más años', 35),
        ('55 - 59 años', 25),
        ('60 - 64 años', 27),
        ('65 - 69 años', 29),
        ('70 - 74 años', 31),
        ('75 - 79 años', 33),
        ('80 y más años', 35),
        ('55 - 59 años', 25),
        ('60 - 64 años', 27),
        ('65 - 69 años', 29),
        ('70 - 74 años', 31),
        ('75 - 79 años', 33),
        ('80 y más años', 35),
    ]
    filas = []
    programa = ''
    for row in rows[inicio + 2:fin]:
        principal = _texto_celda(row, 0)
        rubro = _texto_celda(row, 1)
        if principal:
            programa = principal
        if not rubro:
            continue
        filas.append({
            'tipo_control': programa,
            'rubro': rubro,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'pueblos_originarios': _zero_or_format(row[37]) if 37 < len(row) else '0',
            'migrantes': _zero_or_format(row[38]) if 38 < len(row) else '0',
            'sename': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'snpe': _zero_or_format(row[40]) if 40 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Programa de rehabilitación',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_p05': True,
    }]


def _reemplazar_tabla_a05_o(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION O')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION O')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 19 años', 11),
        ('20 - 24 años', 13),
        ('25 - 29 años', 15),
        ('30 - 34 años', 17),
        ('35 - 39 años', 19),
        ('40 - 44 años', 21),
        ('45 - 49 años', 23),
        ('50 - 54 años', 25),
        ('55 - 59 años', 27),
        ('60 - 64 años', 29),
        ('65 - 69 años', 31),
        ('70 - 74 años', 33),
        ('75 - 79 años', 35),
        ('80 y más años', 37),
    ]
    filas_factores = []
    filas_diagnosticos = []
    bloque = ''
    grupo = ''
    for row in rows[inicio + 3:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        normalized_principal = _normalized_text(principal)
        if normalized_principal == 'FACTORES DE RIESGO Y CONDICIONANTES DE LA SALUD MENTAL':
            bloque = 'factores'
            continue
        if normalized_principal == 'PERSONAS CON DIAGNOSTICOS DE TRASTORNOS MENTALES':
            bloque = 'diagnosticos'
            continue
        if principal:
            grupo = principal
        nombre = subtipo or principal
        if not nombre:
            continue
        if normalized_principal in {'EGRESOS DEL PROGRAMA', 'MOTIVO DE EGRESO'}:
            continue
        fila = {
            'tipo_control': grupo,
            'categoria': nombre,
            'subtipo': subtipo or '',
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'abandono': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'fallecimiento': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'traslado': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'gestantes': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'madre_menor_5': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'pueblos_hombres': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'pueblos_mujeres': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'sename': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'snpe': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'migrantes': _zero_or_format(row[48]) if 48 < len(row) else '0',
            'trans_masculino_femenino': _zero_or_format(row[49]) if 49 < len(row) else '0',
        }
        if bloque == 'factores':
            filas_factores.append(fila)
        elif bloque == 'diagnosticos':
            filas_diagnosticos.append(fila)
    seccion['tablas'] = [{
        'titulo': 'Factores de riesgo y condicionantes de la salud mental',
        'filas': filas_factores,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_o05_factores': True,
    }, {
        'titulo': 'Personas con diagnósticos de trastornos mentales',
        'filas': filas_diagnosticos,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_o05_diagnosticos': True,
    }]


def _reemplazar_tabla_a05_k(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION K')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION K')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('65 - 69 años', 5),
        ('70 - 74 años', 7),
        ('75 - 79 años', 9),
        ('80 y más años', 11),
    ]
    filas = []
    grupo = ''
    for row in rows[inicio + 2:fin]:
        principal = _texto_celda(row, 0)
        subtipo = _texto_celda(row, 1)
        if principal:
            grupo = principal
        if not subtipo:
            continue
        nombre = subtipo
        normalized_nombre = _normalized_text(nombre)
        if normalized_nombre in {'SUBTOTAL', 'TOTAL'}:
            continue
        filas.append({
            'tipo_control': grupo,
            'categoria': nombre,
            'subtipo': subtipo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[13]) if 13 < len(row) else '0',
            'migrantes': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })
    conteos_por_tipo = {}
    for fila in filas:
        conteos_por_tipo[fila['tipo_control']] = conteos_por_tipo.get(fila['tipo_control'], 0) + 1
    tipo_anterior = None
    for fila in filas:
        if fila['tipo_control'] != tipo_anterior:
            fila['mostrar_tipo_control'] = True
            fila['tipo_control_rowspan'] = conteos_por_tipo[fila['tipo_control']]
            tipo_anterior = fila['tipo_control']
        else:
            fila['mostrar_tipo_control'] = False
            fila['tipo_control_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Ingresos al programa del adulto mayor',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_k05': True,
    }]


def _reemplazar_tabla_a05_c(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION C:')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    metodo_actual = ''
    for row in rows[inicio + 3:fin]:
        metodo = _texto_celda(row, 0)
        submetodo = _texto_celda(row, 1)
        if metodo:
            metodo_actual = metodo
        if not submetodo and not metodo:
            continue
        nombre = submetodo if submetodo else metodo
        grupo = metodo_actual if metodo_actual else nombre
        if nombre.upper().startswith('TOTAL'):
            continue
        tipo_rowspan = (
            7 if _normalized_text(metodo_actual).startswith('HORMONAL')
            else 2 if _normalized_text(metodo_actual).startswith((
                'SOLO PRESERVATIVO',
                'ESTERILIZACION QUIRURGICA',
                'PRESERVATIVO PRACTICA SEXUAL SEGURA',
                'LUBRICANTES',
            ))
            else 1
        )
        rangos = []
        for column, label in (
            (4, 'Menos de 15 años'),
            (5, '15 - 19 años'),
            (6, '20 - 24 años'),
            (7, '25 - 29 años'),
            (8, '30 - 34 años'),
            (9, '35 - 39 años'),
            (10, '40 - 44 años'),
            (11, '45 - 49 años'),
            (12, '50 - 54 años'),
            (13, '55 - 59 años'),
            (14, '60 - 64 años'),
            (15, '65 - 69 años'),
            (16, '70 y más años'),
        ):
            rangos.append({
                'rango_etario': label,
                'valor': _zero_or_format(row[column]) if column < len(row) else '0',
            })
        filas.append({
            'tipo_control': grupo,
            'metodo': nombre,
            'tipo_rowspan': tipo_rowspan,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'rangos': rangos,
            'espacios_amigables': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'cambio_metodo': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[18]) if 18 < len(row) else '0',
            'migrantes_menor_20': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'migrantes_mayores_20': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'inicio_precoz': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'post_aborto': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'identidad_trans_masculino': _zero_or_format(row[23]) if 23 < len(row) else '0',
            'identidad_trans_femenino': _zero_or_format(row[24]) if 24 < len(row) else '0',
            'identidad_no_binario': _zero_or_format(row[25]) if 25 < len(row) else '0',
            'personas_discapacidad': _zero_or_format(row[26]) if 26 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos a programa de regulación de fertilidad',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_c05': True,
    }]


def _reemplazar_tabla_a05_b(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION B')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION B:')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        patologia = _texto_celda(row, 0)
        if not patologia:
            continue
        normalized_patologia = _normalized_text(patologia)
        if 'GESTANTES INGRESADAS' in normalized_patologia:
            continue
        filas.append({
            'tipo_control': patologia,
            'patologia': patologia,
            'ingresos_aro': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'victimas_violencia': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'migrantes': _zero_or_format(row[5]) if 5 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingreso de gestantes con patología de alto riesgo obstétrico',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_b05': True,
    }]


def _reemplazar_tabla_a05_a(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION A')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION A:')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('Menor de 14 años', 4),
        ('14 años', 5),
        ('15 - 19 años', 6),
        ('20 - 24 años', 7),
        ('25 - 29 años', 8),
        ('30 - 34 años', 9),
        ('35 - 39 años', 10),
        ('40 - 44 años', 11),
        ('45 - 49 años', 12),
        ('50 - 54 años', 13),
        ('55 y más años', 14),
    ]
    filas = []
    fila_total = None
    for row in rows[inicio + 3:fin]:
        condicion = _texto_celda(row, 0)
        if not condicion:
            continue
        total = _zero_or_format(row[2]) if 2 < len(row) else '0'
        if fila_total is None:
            fila_total = row
        filas.append({
            'tipo_control': condicion,
            'actividad': condicion,
            'resultado': '',
            'profesional': '',
            'total': total,
            'rango_etario': 'Sin desglose etario',
            'sin_sexo': True,
            'rangos': [
                {
                    'rango_etario': label,
                    'valor': _zero_or_format(row[column]) if column < len(row) else '0',
                }
                for label, column in rangos
            ],
            'victimas_violencia': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'ingresos_traslado': _zero_or_format(row[15]) if 15 < len(row) else '0',
            'control_precoz_extrasistema': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'derivacion_ive': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[18]) if 18 < len(row) else '0',
            'no_binarie': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'personas_discapacidad': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'migrantes_menor_20': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'migrantes_mayores_20': _zero_or_format(row[23]) if 23 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Ingresos de gestantes a programa prenatal',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_a05': True,
        'total_a05': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'violencia_a05': _format_number(sum(
            (_number(fila['victimas_violencia']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'traslado_a05': _format_number(sum(
            (_number(fila['ingresos_traslado']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'control_precoz_a05': _format_number(sum(
            (_number(fila['control_precoz_extrasistema']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'derivacion_ive_a05': _format_number(sum(
            (_number(fila['derivacion_ive']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'trans_masculino_a05': _format_number(sum(
            (_number(fila['trans_masculino']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'no_binarie_a05': _format_number(sum(
            (_number(fila['no_binarie']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'discapacidad_a05': _format_number(sum(
            (_number(fila['personas_discapacidad']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'pueblos_a05': _format_number(sum(
            (_number(fila['pueblos_originarios']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'migrantes_menor_20_a05': _format_number(sum(
            (_number(fila['migrantes_menor_20']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'migrantes_mayores_20_a05': _format_number(sum(
            (_number(fila['migrantes_mayores_20']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_p(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION P')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION P')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 2:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'un_profesional': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'dos_o_mas': _zero_or_format(row[3]) if 3 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Encuesta epidemiológica',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_p': True,
    }]


def _reemplazar_tabla_a04_u(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION U')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION U')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total_unidades': _zero_or_format(row[1]) if 1 < len(row) else '0',
        })
    if not filas:
        filas = [
            {'tipo_control': 'BAC febriles', 'concepto': 'BAC febriles', 'total_unidades': '0'},
            {'tipo_control': 'BAC otros eventos epidemiológicos', 'concepto': 'BAC otros eventos epidemiológicos', 'total_unidades': '0'},
        ]
    seccion['tablas'] = [{
        'titulo': 'Búsqueda activa comunitaria',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_u': True,
        'total_u': _format_number(sum(
            (_number(fila['total_unidades']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_t(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION T')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION T')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'menor_100': _zero_or_format(row[2]) if 2 < len(row) else '0',
            '100_250': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mayor_250': _zero_or_format(row[4]) if 4 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Búsqueda activa institucional',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_t': True,
        'total_t': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_s(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION S')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION S')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    grupo = ''
    for row in rows[inicio + 3:fin]:
        grupo_texto = _texto_celda(row, 0)
        detalle = _texto_celda(row, 1)
        if grupo_texto:
            grupo_normalizado = _normalized_text(grupo_texto)
            if grupo_normalizado.startswith('LLAMADAS'):
                grupo = 'Llamadas'
            elif grupo_normalizado.startswith('SEGUIMIENTO'):
                grupo = 'Seguimiento'
        if not detalle:
            continue
        filas.append({
            'tipo_control': grupo,
            'concepto': detalle,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'menor_18': _zero_or_format(row[3]) if 3 < len(row) else '0',
            '18_64': _zero_or_format(row[4]) if 4 < len(row) else '0',
            '65_mas': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'sin_sexo': True,
        })
    seccion['tablas'] = [{
        'titulo': 'Seguimiento de casos y contactos/expuestos',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_s': True,
    }]


def _reemplazar_tabla_a04_r(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION R')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION R')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'menor_18': _zero_or_format(row[2]) if 2 < len(row) else '0',
            '18_64': _zero_or_format(row[3]) if 3 < len(row) else '0',
            '65_mas': _zero_or_format(row[4]) if 4 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Toma de muestras para vigilancia epidemiológica',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_r': True,
        'total_r': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_q(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION Q')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION Q')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('Menor de 18 años', 3),
        ('18 a 64 años', 4),
        ('65 y más años', 5),
    ]
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'tipo_control': concepto,
            'concepto': concepto,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'menor_18': _zero_or_format(row[3]) if 3 < len(row) else '0',
            '18_64': _zero_or_format(row[4]) if 4 < len(row) else '0',
            '65_mas': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'lugar_trabajo': _zero_or_format(row[72]) if 72 < len(row) else '0',
            'institucion': _zero_or_format(row[73]) if 73 < len(row) else '0',
            'grupos_comunitarios': _zero_or_format(row[74]) if 74 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Entrega de quimioprofilaxis',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_q': True,
        'total_q': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_o(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION O')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION O')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    modalidades = [
        ('Sala Estimulación', 2, 5, 7, 9),
        ('Atención Domiciliaria', 11, 14, 16, 18),
        ('Servicio Itinerante', 20, 23, 25, 27),
    ]
    rangos = [
        ('0 - 11 meses', 'hombres', 'femenino'),
        ('12 - 23 meses', 'hombres', 'femenino'),
        ('24 - 59 meses', 'hombres', 'femenino'),
    ]
    filas = []
    for row in rows[inicio + 4:fin]:
        actividad = _texto_celda(row, 0)
        if not actividad:
            continue
        modalidades_fila = []
        for modalidad, total_col, col_0_11, col_12_23, col_24_59 in modalidades:
            modalidades_fila.append({
                'modalidad': modalidad,
                'ambos': _zero_or_format(row[total_col]) if total_col < len(row) else '0',
                'hombres': _zero_or_format(row[total_col + 1]) if total_col + 1 < len(row) else '0',
                'mujeres': _zero_or_format(row[total_col + 2]) if total_col + 2 < len(row) else '0',
                '0_11_hombres': _zero_or_format(row[col_0_11]) if col_0_11 < len(row) else '0',
                '0_11_mujeres': _zero_or_format(row[col_0_11 + 1]) if col_0_11 + 1 < len(row) else '0',
                '12_23_hombres': _zero_or_format(row[col_12_23]) if col_12_23 < len(row) else '0',
                '12_23_mujeres': _zero_or_format(row[col_12_23 + 1]) if col_12_23 + 1 < len(row) else '0',
                '24_59_hombres': _zero_or_format(row[col_24_59]) if col_24_59 < len(row) else '0',
                '24_59_mujeres': _zero_or_format(row[col_24_59 + 1]) if col_24_59 + 1 < len(row) else '0',
            })
        filas.append({
            'tipo_control': actividad,
            'actividad': actividad,
            'profesional': '',
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[29]) if 29 < len(row) else '0',
            'migrantes': _zero_or_format(row[30]) if 30 < len(row) else '0',
            'modalidades': modalidades_fila,
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones en modalidades de apoyo al desarrollo infantil',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_o': True,
        'total_atenciones': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_sala': _format_number(sum(
            (_number(modalidad['ambos']) or Decimal('0') for fila in filas for modalidad in fila['modalidades'] if modalidad['modalidad'] == 'Sala Estimulación'),
            Decimal('0'),
        )),
        'total_domiciliaria': _format_number(sum(
            (_number(modalidad['ambos']) or Decimal('0') for fila in filas for modalidad in fila['modalidades'] if modalidad['modalidad'] == 'Atención Domiciliaria'),
            Decimal('0'),
        )),
        'total_itinerante': _format_number(sum(
            (_number(modalidad['ambos']) or Decimal('0') for fila in filas for modalidad in fila['modalidades'] if modalidad['modalidad'] == 'Servicio Itinerante'),
            Decimal('0'),
        )),
        'total_pueblos': _format_number(sum(
            (_number(fila['pueblos_originarios']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_migrantes': _format_number(sum(
            (_number(fila['migrantes']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tabla_a04_n(sections, rows):
    seccion = next(
        (
            item for item in sections
            if _normalized_text(item['titulo']).startswith('SECCION N')
        ),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (
            index for index, row in enumerate(rows)
            if row and _normalized_text(row[0]).startswith('SECCION N')
        ),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (
            index for index in range(inicio + 1, len(rows))
            if rows[index] and _es_titulo_seccion(rows[index][0])
        ),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 3),
        ('5 - 9 años', 4),
        ('10 - 14 años', 5),
        ('15 - 19 años', 6),
        ('20 - 24 años', 7),
        ('25 - 29 años', 8),
        ('30 - 34 años', 9),
        ('35 - 39 años', 10),
        ('40 - 44 años', 11),
        ('45 - 49 años', 12),
        ('50 - 54 años', 13),
        ('55 - 59 años', 14),
        ('60 - 64 años', 15),
        ('65 - 69 años', 16),
        ('70 - 74 años', 17),
        ('75 - 79 años', 18),
        ('80 y más años', 19),
    ]
    filas = []
    for row in rows[inicio + 3:fin]:
        tipo = _texto_celda(row, 0)
        if not tipo:
            continue
        valores_rango = [
            {
                'rango_etario': label,
                'valor': _zero_or_format(row[column]) if column < len(row) else '0',
            }
            for label, column in rangos
        ]
        filas.append({
            'tipo_control': tipo,
            'tipo_muestra': tipo,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'migrantes': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'rangos': valores_rango,
            'sin_sexo': True,
        })
    seccion['tablas'] = [{
        'titulo': 'Exámenes bacteriológicos procesados',
        'filas': filas,
        'desglose_demografico': [],
        'columnas_adicionales': [],
        'filas_adicionales': [],
        'es_seccion_n': True,
        'total_n': _format_number(sum(
            (_number(fila['total']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_pueblos_n': _format_number(sum(
            (_number(fila['pueblos_originarios']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
        'total_migrantes_n': _format_number(sum(
            (_number(fila['migrantes']) or Decimal('0') for fila in filas),
            Decimal('0'),
        )),
    }]


def _reemplazar_tablas_a07_subsecciones(sections, rows):
    _reemplazar_tabla_a07_a1(sections, rows)
    _reemplazar_tabla_a07_b(sections, rows)
    _reemplazar_tabla_a07_c(sections, rows)
    _reemplazar_tabla_a07_d(sections, rows)
    _reemplazar_tabla_a07_e(sections, rows)
    _reemplazar_tabla_a07_f(sections, rows)
    _reemplazar_tabla_a07_g(sections, rows)
    _reemplazar_tabla_a07_h(sections, rows)


def _reemplazar_tabla_a07_a1(sections, rows):
    seccion = next((
        item for item in sections
        if _normalized_text(item['titulo']).startswith('SECCION A.1')
    ), None)
    if seccion is None:
        return
    inicio = next((
        index for index, row in enumerate(rows)
        if row and _normalized_text(row[0]).startswith('SECCION A.1')
    ), None)
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        especialidad = _texto_celda(row, 0)
        if not especialidad or _normalized_text(especialidad) == 'TOTAL':
            continue
        extras = {
            'interconsultas_total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'interconsultas_aps': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'interconsultas_cae': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'interconsultas_urgencia': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'consultas_tiempo_total': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'consultas_tiempo_aps': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'consultas_tiempo_cae': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'consultas_tiempo_urgencia': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'consultas_criterio_total': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'consultas_criterio_aps': _zero_or_format(row[10]) if 10 < len(row) else '0',
            'consultas_criterio_cae': _zero_or_format(row[11]) if 11 < len(row) else '0',
            'consultas_criterio_urgencia': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'contrarreferencia_total': _zero_or_format(row[13]) if 13 < len(row) else '0',
            'contrarreferencia_menor': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'contrarreferencia_mayor': _zero_or_format(row[15]) if 15 < len(row) else '0',
            'contrarreferencia_alta_menor': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'contrarreferencia_alta_mayor': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'alta_menor': _zero_or_format(row[18]) if 18 < len(row) else '0',
            'alta_mayor': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'inasistente_nuevas': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'inasistente_controles': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'abreviada': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'atencion_sala_menor': _zero_or_format(row[23]) if 23 < len(row) else '0',
            'atencion_sala_mayor': _zero_or_format(row[24]) if 24 < len(row) else '0',
            'consultas_aps_contratados': _zero_or_format(row[25]) if 25 < len(row) else '0',
            'consultas_aps_hospital': _zero_or_format(row[26]) if 26 < len(row) else '0',
            'compras_red_publica': _zero_or_format(row[27]) if 27 < len(row) else '0',
            'compras_privados': _zero_or_format(row[28]) if 28 < len(row) else '0',
            'operativos': _zero_or_format(row[29]) if 29 < len(row) else '0',
            'interconsultas_generadas_menor': _zero_or_format(row[30]) if 30 < len(row) else '0',
            'interconsultas_generadas_mayor': _zero_or_format(row[31]) if 31 < len(row) else '0',
            'consultorias': _zero_or_format(row[32]) if 32 < len(row) else '0',
            'casos_revisados': _zero_or_format(row[33]) if 33 < len(row) else '0',
            'casos_atendidos': _zero_or_format(row[34]) if 34 < len(row) else '0',
        }
        filas.append({
            'especialidad': especialidad,
            'extras': extras,
        })
    seccion['tablas'] = [{
        'titulo': 'Consultas médicas de especialidad',
        'filas': [],
        'filas_a07_a1': filas,
        'es_seccion_a07_a1': True,
    }]


def _reemplazar_tabla_a07_b(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION B')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION B')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 2:fin]:
        atencion = _texto_celda(row, 0)
        if not atencion or _normalized_text(atencion).startswith(('ATENCIONES', 'TOTAL')):
            continue
        filas.append({
            'atencion': atencion,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'rangos': [
                {'rango_etario': str(rows[inicio + 1][c]).strip() if c < len(rows[inicio + 1]) else '', 'valor': _zero_or_format(row[c]) if c < len(row) else '0'}
                for c in range(2, 21)
            ],
            'trans_masculino': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[21]) if 21 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones médicas por programas y policlínicos',
        'filas': [],
        'filas_a07_b': filas,
        'es_seccion_a07_b': True,
    }]


def _reemplazar_tabla_a07_c(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION C')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 17 años', 11),
        ('18 - 19 años', 13),
        ('20 - 24 años', 15),
        ('25 - 29 años', 17),
        ('30 - 34 años', 19),
        ('35 - 39 años', 21),
        ('40 - 44 años', 23),
        ('45 - 49 años', 25),
        ('50 - 54 años', 27),
        ('55 - 59 años', 29),
        ('60 - 64 años', 31),
        ('65 - 69 años', 33),
        ('70 - 74 años', 35),
        ('75 - 79 años', 37),
        ('80 y más años', 39),
    ]
    profesional = ''
    profesional_rowspan = 0
    for row_index, row in enumerate(rows[inicio + 3:fin]):
        profesional_fila = _texto_celda(row, 0)
        subactividad = _texto_celda(row, 1)
        if _normalized_text(profesional_fila).startswith('MATRONA'):
            profesional_fila = 'Matrona/ón'
        subactividad_normalizada = _normalized_text(subactividad)
        if subactividad_normalizada.startswith('ARO POR LEY IVE'):
            subactividad = 'ARO por Ley IVE'
        elif 'GINECOLOG' in subactividad_normalizada:
            subactividad = 'Ginecología y otros'
        elif subactividad_normalizada.startswith('INFERTILIDAD'):
            subactividad = 'Infertilidad'
        if profesional_fila:
            profesional = profesional_fila
        elif subactividad:
            profesional = profesional or 'Matrona/ón'
        mostrar_profesional = bool(profesional_fila)
        profesional_rowspan = 1
        if profesional_fila and profesional_fila == 'Matrona/ón':
            profesional_rowspan = sum(
                1
                for candidate in rows[row_index + inicio + 4:fin]
                if not _texto_celda(candidate, 0) and _texto_celda(candidate, 1)
            ) + 1
        if not profesional or _normalized_text(profesional) == 'TOTAL':
            continue
        filas.append({
            'profesional': profesional,
            'mostrar_profesional': mostrar_profesional,
            'profesional_rowspan': profesional_rowspan,
            'subactividad': subactividad,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'controles': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'migrantes': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'oncologicos_menor': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'oncologicos_mayor': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'pacto_18_29': _zero_or_format(row[47]) if 47 < len(row) else '0',
            'pacto_30_mas': _zero_or_format(row[48]) if 48 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Consultas y controles por otros profesionales',
        'filas': [],
        'filas_a07_c': filas,
        'es_seccion_a07_c': True,
    }]


def _reemplazar_tabla_a07_d(sections, rows):
    seccion = next(
        (item for item in sections if (
            _normalized_text(item['titulo']).startswith('SECCION D')
            or 'INFECCION TRANSMISION SEXUAL' in _normalized_text(item['titulo'])
        )),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION D')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 17 años', 11),
        ('18 - 19 años', 13),
        ('20 - 24 años', 15),
        ('25 - 29 años', 17),
        ('30 - 34 años', 19),
        ('35 - 39 años', 21),
        ('40 - 44 años', 23),
        ('45 - 49 años', 25),
        ('50 - 54 años', 27),
        ('55 - 59 años', 29),
        ('60 - 64 años', 31),
        ('65 - 69 años', 33),
        ('70 - 74 años', 35),
        ('75 - 79 años', 37),
        ('80 y más años', 39),
    ]
    actividad = ''
    profesional = ''
    for row_index, row in enumerate(rows[inicio + 3:fin]):
        actividad_fila = _texto_celda(row, 0)
        profesional_fila = _texto_celda(row, 1)
        if actividad_fila:
            actividad = actividad_fila
        if profesional_fila:
            profesional = profesional_fila
        if not profesional:
            continue
        actividad_rowspan = 1
        profesional_rowspan = 1
        mostrar_actividad = bool(actividad_fila)
        mostrar_profesional = bool(profesional_fila)
        if actividad_fila:
            actividad_rowspan = 1
            candidate_index = inicio + 4 + row_index
            while candidate_index < fin:
                candidate = rows[candidate_index]
                if _texto_celda(candidate, 0):
                    break
                actividad_rowspan += 1
                candidate_index += 1
        filas.append({
            'actividad': actividad,
            'mostrar_actividad': mostrar_actividad,
            'actividad_rowspan': actividad_rowspan,
            'profesional': profesional,
            'mostrar_profesional': mostrar_profesional,
            'profesional_rowspan': profesional_rowspan,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'migrantes': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'sename': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'proteccion_ninez': _zero_or_format(row[47]) if 47 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Consultas ITS y controles de salud sexual',
        'filas': [],
        'filas_a07_d': filas,
        'es_seccion_a07_d': True,
    }]


def _reemplazar_tabla_a07_h(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION H')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION H')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    rangos = [
        ('18 - 19 años', 2),
        ('20 - 24 años', 4),
        ('25 - 29 años', 6),
        ('30 años o más', 8),
    ]
    for row in rows[inicio + 4:fin]:
        actividad = _texto_celda(row, 0)
        if not actividad:
            continue
        filas.append({
            'actividad': actividad,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'trans_masculino': _zero_or_format(row[10]) if 10 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[11]) if 11 < len(row) else '0',
            'no_binario': _zero_or_format(row[12]) if 12 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Terapia hormonal género afirmativa',
        'filas': [],
        'filas_a07_h': filas,
        'es_seccion_a07_h': True,
    }]


def _reemplazar_tabla_a07_g(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION G')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION G')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 4:fin]:
        actividad = _texto_celda(row, 0)
        if not actividad:
            continue
        filas.append({
            'actividad': actividad,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'menor_hombres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'menor_mujeres': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'adulto_hombres': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'adulto_mujeres': _zero_or_format(row[8]) if 8 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Actividades Comité Oncológico',
        'filas': [],
        'filas_a07_g': filas,
        'es_seccion_a07_g': True,
    }]


def _reemplazar_tabla_a07_f(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION F')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION F')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 17 años', 11),
        ('18 - 19 años', 13),
        ('20 - 24 años', 15),
        ('25 y más años', 17),
    ]
    filas = []
    tipo_actividad = ''
    for row_index, row in enumerate(rows[inicio + 4:fin]):
        actividad_fila = _texto_celda(row, 0)
        subactividad = _texto_celda(row, 1)
        if _normalized_text(actividad_fila).startswith('ANALISIS DE CASOS'):
            actividad_fila = 'Análisis de casos'
        elif _normalized_text(actividad_fila).startswith('VULNERACIONES IDENTIFICADAS'):
            actividad_fila = 'Vulneraciones identificadas'
        subactividad_normalizada = _normalized_text(subactividad)
        if subactividad_normalizada.startswith('SOSPECHA DE MALTRATO INFANTIL'):
            subactividad = 'Sospecha de Maltrato Infantil'
        elif subactividad_normalizada.startswith('MALTRATO INFANTIL'):
            subactividad = 'Maltrato infantil'
        elif subactividad_normalizada.startswith('SOSPECHA DE ABUSO SEXUAL'):
            subactividad = 'Sospecha de Abuso Sexual'
        elif subactividad_normalizada.startswith('ABUSO SEXUAL INFANTIL'):
            subactividad = 'Abuso sexual infantil'
        elif subactividad_normalizada.startswith('NEGLIGENCIA'):
            subactividad = 'Negligencia'
        elif subactividad_normalizada.startswith('OTRAS'):
            subactividad = 'Otras'
        if actividad_fila:
            tipo_actividad = actividad_fila
        if not tipo_actividad:
            continue
        tipo_rowspan = 1
        mostrar_tipo = bool(actividad_fila)
        if actividad_fila:
            candidate_index = inicio + 5 + row_index
            while candidate_index < fin:
                candidate = rows[candidate_index]
                if _texto_celda(candidate, 0):
                    break
                tipo_rowspan += 1
                candidate_index += 1
        filas.append({
            'tipo_actividad': tipo_actividad,
            'mostrar_tipo': mostrar_tipo,
            'tipo_rowspan': tipo_rowspan,
            'subactividad': subactividad,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'sesiones': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'gestantes': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'migrantes': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'sename': _zero_or_format(row[23]) if 23 < len(row) else '0',
            'proteccion_ninez': _zero_or_format(row[24]) if 24 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[25]) if 25 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[26]) if 26 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Actividades Comité de Protección de Infancia y Adolescencia',
        'filas': [],
        'filas_a07_f': filas,
        'es_seccion_a07_f': True,
    }]


def _reemplazar_tabla_a07_e(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION E')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION E')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('15 - 17 años', 5),
        ('18 - 19 años', 7),
        ('20 - 24 años', 9),
        ('25 - 29 años', 11),
        ('30 - 34 años', 13),
        ('35 - 39 años', 15),
        ('40 - 44 años', 17),
        ('45 - 49 años', 19),
        ('50 - 54 años', 21),
        ('55 - 59 años', 23),
        ('60 - 64 años', 25),
        ('65 - 69 años', 27),
        ('70 - 74 años', 29),
        ('75 - 79 años', 31),
        ('80 y más años', 33),
    ]
    filas = []
    actividad = ''
    for row_index, row in enumerate(rows[inicio + 3:fin]):
        actividad_fila = _texto_celda(row, 0)
        riesgo = _texto_celda(row, 1)
        actividad_normalizada = _normalized_text(actividad_fila)
        if 'INGRESO A ATENCION DE PDE' in actividad_normalizada:
            actividad_fila = 'Ingreso a Atención de PDE'
        elif 'SEGUIMIENTO DE PDE' in actividad_normalizada:
            actividad_fila = 'Seguimiento de PDE'
        elif 'CONTINUIDAD EN LA GESTION' in actividad_normalizada:
            actividad_fila = 'Continuidad en la Gestión (PDE-APS)'
        elif 'ACTIVIDADES DE GESTION DE PDE' in actividad_normalizada:
            actividad_fila = 'Actividades de Gestión de PDE'
        elif 'INASISTENTE A ATENCION' in actividad_normalizada:
            actividad_fila = 'Inasistente a Atención de PDE (NSP)'
        if actividad_fila:
            actividad = actividad_fila
        if not riesgo:
            continue
        actividad_rowspan = 1
        mostrar_actividad = bool(actividad_fila)
        if actividad_fila:
            candidate_index = inicio + 4 + row_index
            while candidate_index < fin:
                candidate = rows[candidate_index]
                if _texto_celda(candidate, 0):
                    break
                actividad_rowspan += 1
                candidate_index += 1
        filas.append({
            'actividad': actividad,
            'mostrar_actividad': mostrar_actividad,
            'actividad_rowspan': actividad_rowspan,
            'riesgo': riesgo,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'procedencia_aps': _zero_or_format(row[35]) if 35 < len(row) else '0',
            'procedencia_cae': _zero_or_format(row[36]) if 36 < len(row) else '0',
            'procedencia_hospital': _zero_or_format(row[37]) if 37 < len(row) else '0',
            'procedencia_urgencia': _zero_or_format(row[38]) if 38 < len(row) else '0',
            'egreso_otros': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'tipo_presencial': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'tipo_remota': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'migrantes': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[43]) if 43 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Actividades de Profesional de Enlace',
        'filas': [],
        'filas_a07_e': filas,
        'es_seccion_a07_e': True,
    }]


def _reemplazar_tabla_a08_c(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION C')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION C')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 2:fin]:
        especialidad = _texto_celda(row, 0)
        if not especialidad:
            continue
        filas.append({
            'especialidad': especialidad,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'de_turno': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'consultor': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'otros': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'es_total': _normalized_text(especialidad) == 'TOTAL',
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones por especialidad',
        'filas': [],
        'filas_a08_c': filas,
        'es_seccion_a08_c': True,
    }]


def _reemplazar_tabla_a08_d(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION D')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION D')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 19 años', 11),
        ('20 - 24 años', 13),
        ('25 - 29 años', 15),
        ('30 - 34 años', 17),
        ('35 - 39 años', 19),
        ('40 - 44 años', 21),
        ('45 - 49 años', 23),
        ('50 - 54 años', 25),
        ('55 - 59 años', 27),
        ('60 - 64 años', 29),
        ('65 - 69 años', 31),
        ('70 - 74 años', 33),
        ('75 - 79 años', 35),
        ('80 y más años', 37),
    ]
    principal = None
    situaciones = []
    ingreso_actual = None
    for row in rows[inicio + 4:fin]:
        etiqueta = _texto_celda(row, 0)
        subetiqueta = _texto_celda(row, 1)
        if _normalized_text(etiqueta).startswith('TOTAL DE PACIENTES'):
            principal = {
                'tipo': 'Total de pacientes',
                'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'hospitalizacion_domiciliaria': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'rangos': [
                    {
                        'rango_etario': label,
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for label, column in rangos
                ],
            }
            continue
        if _normalized_text(etiqueta).startswith('PACIENTES QUE INGRESAN A CAMA HOSPITALARIA'):
            ingreso_actual = {
                'tipo': etiqueta,
                'demoras': [],
            }
            situaciones.append(ingreso_actual)
            if subetiqueta:
                ingreso_actual['demoras'].append({
                    'demora': subetiqueta,
                    'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                    'hospitalizacion_domiciliaria': _zero_or_format(row[40]) if 40 < len(row) else '0',
                    'rangos': [
                        {
                            'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                            'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                        }
                        for _, column in rangos
                    ],
                })
            continue
        if subetiqueta and ingreso_actual is not None:
            ingreso_actual['demoras'].append({
                'demora': subetiqueta,
                'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'hospitalizacion_domiciliaria': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'rangos': [
                    {
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for _, column in rangos
                ],
            })
            continue
        if etiqueta:
            ingreso_actual = None
            situaciones.append({
                'tipo': etiqueta,
                'demoras': [],
                'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
                'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
                'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
                'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
                'hospitalizacion_domiciliaria': _zero_or_format(row[40]) if 40 < len(row) else '0',
                'rangos': [
                    {
                        'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                        'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                    }
                    for _, column in rangos
                ],
            })
    seccion['tablas'] = [{
        'titulo': 'Pacientes en espera de hospitalización',
        'filas': [],
        'principal_a08_d': principal,
        'situaciones_a08_d': situaciones,
        'es_seccion_a08_d': True,
    }]


def _reemplazar_tabla_a08_e(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION E')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION E')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    titulo = ''
    filas = []
    for row in rows[inicio + 1:fin]:
        categoria = _texto_celda(row, 0)
        demora = _texto_celda(row, 2)
        if categoria:
            titulo = categoria
        if not demora:
            continue
        filas.append({
            'categoria': titulo,
            'demora': demora,
            'total': _zero_or_format(row[3]) if 3 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Pacientes con indicación de observación',
        'filas': [],
        'filas_a08_e': filas,
        'es_seccion_a08_e': True,
    }]


def _reemplazar_tabla_a08_r(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION R')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION R')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    rangos = [
        ('0 - 4 años', 4),
        ('5 - 9 años', 6),
        ('10 - 14 años', 8),
        ('Mayor 15 años', 10),
    ]
    for row in rows[inicio + 5:fin]:
        animal = _texto_celda(row, 0)
        if not animal:
            continue
        filas.append({
            'animal': animal,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'unica': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'multiple': _zero_or_format(row[13]) if 13 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Identificación del animal mordedor',
        'filas': [],
        'filas_a08_r': filas,
        'es_seccion_a08_r': True,
    }]


def _reemplazar_tabla_a08_p(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION P')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION P')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 2:fin]:
        tipo = _texto_celda(row, 0)
        if not tipo:
            continue
        filas.append({
            'tipo': tipo,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'de_turno': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'de_llamada': _zero_or_format(row[3]) if 3 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones médicas por violencia sexual',
        'filas': [],
        'filas_a08_p': filas,
        'es_seccion_a08_p': True,
    }]


def _reemplazar_tabla_a08_n(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION N')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION N')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 4),
        ('5 - 9 años', 6),
        ('10 - 14 años', 8),
        ('15 - 19 años', 10),
        ('20 - 24 años', 12),
        ('25 - 29 años', 14),
        ('30 - 34 años', 16),
        ('35 - 39 años', 18),
        ('40 - 44 años', 20),
        ('45 - 49 años', 22),
    ]
    filas = []
    for row in rows[inicio + 4:fin]:
        causa = _texto_celda(row, 0)
        if not causa:
            continue
        filas.append({
            'causa': causa,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })
    seccion['tablas'] = [{
        'titulo': 'Clasificación por grandes grupos de diagnósticos',
        'filas': [],
        'filas_a08_n': filas,
        'es_seccion_a08_n': True,
    }]


def _reemplazar_tabla_a08_m(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION M')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION M')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    grupos = []
    grupo_actual = None
    for row in rows[inicio + 3:fin]:
        tipo = _texto_celda(row, 0)
        medio = _texto_celda(row, 1)
        if tipo:
            grupo_actual = {
                'tipo': tipo,
                'filas': [],
            }
            grupos.append(grupo_actual)
        if medio is None:
            continue
        if grupo_actual is None:
            continue
        grupo_actual['filas'].append({
            'medio': medio,
            'ambos': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'samu': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'no_samu': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'beneficiarios': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'compra_servicios': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'otros': _zero_or_format(row[7]) if 7 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Traslado secundario',
        'filas': [],
        'grupos_a08_m': grupos,
        'es_seccion_a08_m': True,
    }]


def _reemplazar_tabla_a08_l(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION L')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION L')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    tipo_actual = ''
    grupos = []
    for row in rows[inicio + 2:fin]:
        tipo = _texto_celda(row, 0)
        detalle = _texto_celda(row, 1)
        if tipo:
            tipo_actual = tipo
        if not detalle:
            continue
        fila = {
            'tipo': tipo_actual,
            'detalle': detalle,
            'mostrar_tipo': bool(tipo),
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'beneficiarios': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'compra_servicios': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'otros': _zero_or_format(row[5]) if 5 < len(row) else '0',
        }
        existente = next((grupo for grupo in grupos if grupo['tipo'] == tipo_actual), None)
        if existente is None:
            existente = {'tipo': tipo_actual, 'filas': []}
            grupos.append(existente)
        existente['filas'].append(fila)
    seccion['tablas'] = [{
        'titulo': 'Traslados primarios',
        'filas': [],
        'grupos_a08_l': grupos,
        'es_seccion_a08_l': True,
    }]


def _reemplazar_tabla_a08_k(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION K')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION K')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    accion = ''
    filas = []
    for row in rows[inicio + 3:fin]:
        accion_fila = _texto_celda(row, 0)
        subaccion = _texto_celda(row, 1)
        if accion_fila:
            accion = accion_fila
        if not subaccion:
            continue
        filas.append({
            'accion': accion,
            'subaccion': subaccion,
            'mostrar_accion': bool(accion_fila),
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'criticas': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'no_criticas': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'beneficiarios': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'critico_0_20': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'critico_20_40': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'critico_40': _zero_or_format(row[8]) if 8 < len(row) else '0',
            'no_critico_0_20': _zero_or_format(row[9]) if 9 < len(row) else '0',
            'no_critico_20_40': _zero_or_format(row[10]) if 10 < len(row) else '0',
            'no_critico_40': _zero_or_format(row[11]) if 11 < len(row) else '0',
            'atributo_0_8': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'atributo_9_20': _zero_or_format(row[13]) if 13 < len(row) else '0',
            'atributo_20_40': _zero_or_format(row[14]) if 14 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Intervenciones pre hospitalarias',
        'filas': [],
        'filas_a08_k': filas,
        'es_seccion_a08_k': True,
    }]


def _reemplazar_tabla_a08_j(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION J')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION J')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    tipo_accion = ''
    for row in rows[inicio + 1:fin]:
        accion = _texto_celda(row, 0)
        subaccion = _texto_celda(row, 1)
        if accion:
            tipo_accion = accion
        if not subaccion:
            continue
        filas.append({
            'tipo_accion': tipo_accion,
            'subaccion': subaccion,
            'total_llamadas': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'llamadas_validas': _zero_or_format(row[3]) if 3 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Llamados de urgencia',
        'filas': [],
        'filas_a08_j': filas,
        'es_seccion_a08_j': True,
    }]


def _reemplazar_tabla_a08_i(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION I')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION I')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        patologia = _texto_celda(row, 0)
        if not patologia:
            continue
        filas.append({
            'patologia': patologia,
            'cantidad': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'es_total': _normalized_text(patologia) == 'TOTAL',
        })
    seccion['tablas'] = [{
        'titulo': 'Motivos de atención por emergencia obstétrica',
        'filas': [],
        'filas_a08_i': filas,
        'es_seccion_a08_i': True,
    }]


def _reemplazar_tabla_a08_h(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION H')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION H')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('10 - 14 años', 3),
        ('15 - 19 años', 4),
        ('20 - 24 años', 5),
        ('25 - 34 años', 6),
        ('35 - 44 años', 7),
        ('45 - 54 años', 8),
    ]
    concepto = ''
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto_fila = _texto_celda(row, 0)
        subconcepto = _texto_celda(row, 1)
        if concepto_fila:
            concepto = concepto_fila
        if not subconcepto:
            continue
        filas.append({
            'concepto': concepto,
            'subconcepto': subconcepto,
            'mostrar_concepto': bool(concepto_fila),
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'valor': _zero_or_format(row[column]) if column < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[9]) if 9 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones por anticoncepción de emergencia',
        'filas': [],
        'filas_a08_h': filas,
        'es_seccion_a08_h': True,
    }]


def _reemplazar_tabla_a08_g1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION G.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION G.1')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 3:fin]:
        concepto = _texto_celda(row, 0)
        if not concepto:
            continue
        filas.append({
            'concepto': concepto,
            'pareja': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'familiar': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'conocido': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'desconocido': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'hombres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'mujeres': _zero_or_format(row[6]) if 6 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Caracterización del agresor',
        'filas': [],
        'filas_a08_g1': filas,
        'es_seccion_a08_g1': True,
    }]


def _reemplazar_tabla_a08_a3(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION A.3')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION A.3')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4', 4),
        ('5 - 9', 6),
        ('10 - 14', 8),
        ('15 - 19', 10),
        ('20 - 24', 12),
        ('25 - 29', 14),
        ('30 - 34', 16),
        ('35 - 39', 18),
        ('40 - 44', 20),
        ('45 - 49', 22),
        ('50 - 54', 24),
        ('55 - 59', 26),
        ('60 - 64', 28),
        ('65 - 69', 30),
        ('70 - 74', 32),
        ('75 - 79', 34),
        ('80 y más', 36),
    ]
    filas = []
    for row in rows[inicio + 4:fin]:
        profesional = _texto_celda(row, 0)
        if not profesional:
            continue
        filas.append({
            'profesional': profesional,
            'total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'hombres_total': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'mujeres_total': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[38]) if 38 < len(row) else '0',
            'demanda': _zero_or_format(row[39]) if 39 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Atenciones por profesional',
        'filas': [],
        'filas_a08_a3': filas,
        'es_seccion_a08_a3': True,
    }]


def _reemplazar_tabla_a03(sections, rows, prefijo):
    """REM-A03 secciones A.1 y A.2: actividad/resultado por rango etario y sexo."""
    seccion = next(
        (s for s in sections if _normalized_text(s['titulo']).startswith(prefijo)),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (i for i, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith(prefijo)),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (i for i in range(inicio + 1, len(rows))
         if rows[i] and _es_titulo_seccion(rows[i][0])),
        len(rows),
    )
    bloque = rows[inicio + 1:fin]
    fila_sexo = next(
        (row for row in bloque if any(_normalized_text(v) == 'AMBOS SEXOS' for v in row)),
        None,
    )
    candidatas = bloque[:bloque.index(fila_sexo)] if fila_sexo is not None else bloque
    fila_edades = max(
        candidatas,
        key=lambda row: sum(1 for v in row if isinstance(v, str) and _es_etiqueta_edad(v)),
        default=None,
    )
    if fila_edades is None or not any(
        isinstance(v, str) and _es_etiqueta_edad(v) for v in fila_edades
    ):
        return
    sin_sexo = fila_sexo is None
    if sin_sexo:
        # Sin desglose por sexo (A.5): una columna por control programático.
        col_total = next(
            (i for row in bloque for i, v in enumerate(row) if _normalized_text(v) == 'TOTAL'),
            None,
        )
        if col_total is None:
            return
    else:
        col_total = next(i for i, v in enumerate(fila_sexo) if _normalized_text(v) == 'AMBOS SEXOS')
    col_pueblos = col_migrantes = None
    header_limit = (
        bloque.index(fila_sexo) + 1
        if fila_sexo is not None
        else bloque.index(fila_edades) + 1
    )
    for row in bloque[:header_limit]:
        for i, v in enumerate(row):
            texto = _normalized_text(v)
            if texto == 'PUEBLOS ORIGINARIOS':
                col_pueblos = i
            elif texto == 'MIGRANTES':
                col_migrantes = i
    if _normalized_text(prefijo).startswith('SECCION A.3'):
        col_pueblos = None
        col_migrantes = None
    if sin_sexo:
        rangos = [
            (' '.join(v.split()), i, True) for i, v in enumerate(fila_edades)
            if isinstance(v, str) and v.strip() and _es_etiqueta_edad(v)
        ]
    else:
        rangos = _rangos_con_sexo(
            bloque, fila_edades, fila_sexo, col_total, {col_pueblos, col_migrantes},
        )
    filas = []
    actividad = ''
    indice_sexo = bloque.index(fila_edades if sin_sexo else fila_sexo)
    for row in bloque[indice_sexo + 1:]:
        etiqueta_a = row[0].strip() if isinstance(row[0], str) else ''
        etiqueta_b = row[1].strip() if len(row) > 1 and isinstance(row[1], str) else ''
        if etiqueta_a:
            actividad = etiqueta_a
        if not (etiqueta_a or etiqueta_b) or etiqueta_a.startswith('*'):
            continue
        if etiqueta_b:
            nombre = f'{actividad}: {etiqueta_b}'
        else:
            nombre = etiqueta_a
        if sin_sexo:
            ambos, hombres, mujeres = _number(row[col_total]), None, None
        else:
            ambos, hombres, mujeres = (_number(row[col_total + k]) for k in range(3))
        pueblos = _number(row[col_pueblos]) if col_pueblos is not None and col_pueblos < len(row) else None
        migrantes = _number(row[col_migrantes]) if col_migrantes is not None and col_migrantes < len(row) else None
        for rango, col, simple in rangos:
            if sin_sexo:
                valor = _number(row[col]) if col < len(row) else None
                filas.append({
                    'tipo_control': nombre,
                    'actividad': actividad,
                    'resultado': etiqueta_b,
                    'profesional': '',
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(valor),
                    'tiene_desglose_sexo_etario': False,
                    'sin_sexo': True,
                    'pueblos_originarios': _format_number(pueblos) or '0',
                    'migrantes': _format_number(migrantes) or '0',
                })
                continue
            if simple:
                valor = _number(row[col]) if col < len(row) else None
                filas.append({
                    'tipo_control': nombre,
                    'actividad': actividad,
                    'resultado': etiqueta_b,
                    'profesional': '',
                    'total': _format_number(ambos) or '0',
                    'rango_etario': rango,
                    'total_rango': _format_number(valor),
                    'tiene_desglose_sexo_etario': False,
                    'rango_simple': True,
                    'masculino_total': _format_number(hombres) or '0',
                    'femenino_total': _format_number(mujeres) or '0',
                    'pueblos_originarios': _format_number(pueblos) or '0',
                    'migrantes': _format_number(migrantes) or '0',
                    'tiene_origen': col_pueblos is not None,
                })
                continue
            masculino = _number(row[col]) if col < len(row) else None
            femenino = _number(row[col + 1]) if col + 1 < len(row) else None
            suma = (masculino or Decimal('0')) + (femenino or Decimal('0'))
            filas.append({
                'tipo_control': nombre,
                'actividad': actividad,
                'resultado': etiqueta_b,
                'profesional': '',
                'total': _format_number(ambos) or '0',
                'rango_etario': rango,
                'total_rango': _format_number(suma),
                'tiene_desglose_sexo_etario': True,
                'masculino_rango': _format_number(masculino),
                'femenino_rango': _format_number(femenino),
                'masculino_total': _format_number(hombres) or '0',
                'femenino_total': _format_number(mujeres) or '0',
                'pueblos_originarios': _format_number(pueblos) or '0',
                'migrantes': _format_number(migrantes) or '0',
                'tiene_origen': col_pueblos is not None,
            })
    if filas:
        tabla = seccion['tablas'][0] if seccion['tablas'] else {
            'titulo': 'EVALUACIONES POR EDAD DEL NIÑO',
            'desglose_demografico': [], 'columnas_adicionales': [],
            'filas_adicionales': [], 'es_seccion_f': False,
        }
        tabla['filas'] = filas
        seccion['tablas'] = [tabla]


def _reemplazar_tabla_a03_a5(sections, rows):
    """REM-A03 sección A.5: alimentación por tipo y control programático."""
    seccion = next(
        (s for s in sections if _normalized_text(s['titulo']).startswith('SECCION A.5')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (i for i, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION A.5')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (i for i in range(inicio + 1, len(rows))
         if rows[i] and _es_titulo_seccion(rows[i][0])),
        len(rows),
    )
    header_row = next(
        (row for row in rows[inicio + 1:fin]
         if any(isinstance(value, str) and 'CONTROL PROGRAM' in _normalized_text(value)
                for value in row)),
        None,
    )
    if header_row is None:
        return
    control_header_row = next(
        (row for row in rows[inicio + 1:fin]
         if any(isinstance(value, str) and _normalized_text(value) in {
             'DIADA HASTA 10 DIAS DE VIDA',
             'DEL 1 MES',
             'DEL 3 MES',
         } for value in row)),
        None,
    )
    if control_header_row is None:
        return
    columnas = []
    for i, value in enumerate(control_header_row):
        if isinstance(value, str) and value.strip():
            nombre = ' '.join(value.split())
            normalized = _normalized_text(nombre)
            if not normalized.startswith(('PUEBLOS', 'MIGRANTES')):
                columnas.append({'key': f'a03_a5_col_{i}', 'label': nombre, 'column': i})
    if not columnas:
        return
    pueblos_column = next(
        (
            i for row in rows[inicio + 1:fin]
            for i, value in enumerate(row)
            if isinstance(value, str)
            and 'PUEBLOS ORIGINARIOS' in _normalized_text(value)
        ),
        None,
    )
    migrantes_column = next(
        (
            i for row in rows[inicio + 1:fin]
            for i, value in enumerate(row)
            if isinstance(value, str)
            and _normalized_text(value) == 'MIGRANTES'
        ),
        None,
    )
    header_index = rows.index(control_header_row)
    filas = []
    for row in rows[header_index + 1:fin]:
        nombre = row[0].strip() if isinstance(row[0], str) and row[0].strip() else ''
        if not nombre:
            continue
        total = _number(row[2]) if 2 < len(row) else None
        filas.append({
            'tipo_control': nombre,
            'total': _format_number(total) or '0',
            'valores': [
                _format_number(_number(row[columna['column']]))
                if columna['column'] < len(row) and _number(row[columna['column']]) is not None
                else '0'
                for columna in columnas
            ],
            'pueblos_originarios': (
                _format_number(_number(row[pueblos_column]))
                if pueblos_column is not None and pueblos_column < len(row)
                and _number(row[pueblos_column]) is not None else '0'
            ),
            'migrantes': (
                _format_number(_number(row[migrantes_column]))
                if migrantes_column is not None and migrantes_column < len(row)
                and _number(row[migrantes_column]) is not None else '0'
            ),
        })
    if not filas:
        return
    tabla = seccion['tablas'][0] if seccion['tablas'] else {'titulo': seccion['titulo']}
    tabla['titulo'] = 'Tipo de alimentación'
    tabla['filas_a03_a5'] = filas
    tabla['columnas_a03_a5'] = columnas
    tabla['es_seccion_a03_a5'] = True
    tabla['filas'] = []
    seccion['tablas'] = [tabla]


def _reemplazar_tabla_a03_columnas(sections, rows, prefijo):
    """REM-A03 secciones B.1 a B.3: filas por concepto y una columna por cada encabezado, sin sexo."""
    seccion = next(
        (s for s in sections if _normalized_text(s['titulo']).startswith(prefijo)),
        None,
    )
    inicio = next(
        (i for i, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith(prefijo)),
        None,
    )
    if seccion is None or inicio is None:
        return
    fin = next(
        (i for i in range(inicio + 1, len(rows))
         if rows[i] and _es_titulo_seccion(rows[i][0])),
        len(rows),
    )
    bloque = rows[inicio + 1:fin]
    encabezado = next(
        (row for row in bloque
         if any(isinstance(v, str) and v.strip() for v in row[1:])),
        None,
    )
    if encabezado is None:
        return
    columnas = [
        (' '.join(v.split()), i) for i, v in enumerate(encabezado)
        if i > 0 and isinstance(v, str) and v.strip()
    ]
    primera = columnas[0][1]
    filas = []
    actividad = ''
    for row in bloque[bloque.index(encabezado) + 1:]:
        etiqueta_a = row[0].strip() if isinstance(row[0], str) else ''
        etiqueta_b = row[1].strip() if primera > 1 and isinstance(row[1], str) else ''
        if etiqueta_a:
            actividad = etiqueta_a
        if not (etiqueta_a or etiqueta_b):
            continue
        nombre = f'{actividad}: {etiqueta_b}' if etiqueta_b else etiqueta_a
        for titulo, col in columnas:
            valor = _number(row[col]) if col < len(row) else None
            filas.append({
                'tipo_control': nombre,
                'actividad': actividad,
                'resultado': etiqueta_b,
                'profesional': '',
                'total': '0',
                'rango_etario': titulo,
                'total_rango': _format_number(valor),
                'tiene_desglose_sexo_etario': False,
                'sin_sexo': True,
                'sin_total': True,
                'pueblos_originarios': '0',
                'migrantes': '0',
            })
    if filas:
        tabla = seccion['tablas'][0] if seccion['tablas'] else {
            'titulo': seccion['titulo'],
            'desglose_demografico': [], 'columnas_adicionales': [],
            'filas_adicionales': [], 'es_seccion_f': False,
        }
        tabla['filas'] = filas
        seccion['tablas'] = [tabla]


def _reemplazar_tabla_a06_a1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION A.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION A.1')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 19 años', 11),
        ('20 - 24 años', 13),
        ('25 - 29 años', 15),
        ('30 - 34 años', 17),
        ('35 - 39 años', 19),
        ('40 - 44 años', 21),
        ('45 - 49 años', 23),
    ]
    filas = []
    actividad = ''
    conteos = {}
    for row in rows[inicio + 1:fin]:
        actividad_fila = _texto_celda(row, 0)
        profesional = _texto_celda(row, 1)
        if actividad_fila and _normalized_text(actividad_fila).startswith(
            ('INTERVENCION PSICOSOCIAL', 'PSICODIAGNOSTICO', 'PSICOTERAPIA')
        ):
            break
        if _normalized_text(actividad_fila) == 'ACTIVIDAD' and _normalized_text(profesional) == 'PROFESIONAL':
            continue
        if actividad_fila:
            actividad = actividad_fila
        if not profesional:
            continue
        if _normalized_text(profesional) == 'TOTAL':
            continue
        filas.append({
            'actividad': actividad,
            'profesional': profesional,
            'ambos_sexos': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'demencia': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'cuidadores_demencia': _zero_or_format(row[47]) if 47 < len(row) else '0',
        })
    for fila in filas:
        conteos[fila['actividad']] = conteos.get(fila['actividad'], 0) + 1
    actividad_anterior = None
    for fila in filas:
        if fila['actividad'] != actividad_anterior:
            fila['mostrar_actividad'] = True
            fila['actividad_rowspan'] = conteos[fila['actividad']]
            actividad_anterior = fila['actividad']
        else:
            fila['mostrar_actividad'] = False
            fila['actividad_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Controles de atención primaria / especialidades',
        'filas': [],
        'filas_a06_a1': filas,
        'es_seccion_a06_a1': True,
    }]


def _reemplazar_tabla_a06_a2(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION A.2')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION A.2')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 7),
        ('5 - 9 años', 9),
        ('10 - 14 años', 11),
        ('15 - 19 años', 13),
        ('20 - 24 años', 15),
        ('25 - 29 años', 17),
        ('30 - 34 años', 19),
        ('35 - 39 años', 21),
        ('40 - 44 años', 23),
        ('45 - 49 años', 25),
        ('50 - 54 años', 27),
        ('55 - 59 años', 29),
        ('60 - 64 años', 31),
        ('65 - 69 años', 33),
        ('70 - 74 años', 35),
        ('75 - 79 años', 37),
        ('80 y más años', 39),
    ]
    filas = []
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        normalized = _normalized_text(actividad)
        if not actividad or normalized in {'ACTIVIDAD', 'TOTAL'}:
            continue
        filas.append({
            'actividad': actividad,
            'total_recibidas': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'infanto_adolescente': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'adulto': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'casos_revisados': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'hombres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'mujeres': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'migrantes': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'sename': _zero_or_format(row[43]) if 43 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[44]) if 44 < len(row) else '0',
            'sospecha_demencia': _zero_or_format(row[45]) if 45 < len(row) else '0',
            'diagnostico_demencia': _zero_or_format(row[46]) if 46 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })
    seccion['tablas'] = [{
        'titulo': 'Consultorías y teleconsultorías recibidas',
        'filas': [],
        'filas_a06_a2': filas,
        'es_seccion_a06_a2': True,
    }]


def _reemplazar_tabla_a06_a3(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION A.3')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION A.3')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    participantes = [
        ('Médico psiquiatra', 7),
        ('Médico Psiquiatría más un profesional', 8),
        ('Médico Psiquiatría más dos profesionales', 9),
        ('Médico Psiquiatría con más de dos profesionales', 10),
        ('Dos profesionales', 11),
        ('Más de dos profesionales', 12),
    ]
    filas = []
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        if not actividad:
            continue
        normalized = _normalized_text(actividad)
        if normalized.startswith(('ACTIVIDAD', 'TOTAL')):
            continue
        filas.append({
            'actividad': actividad,
            'total_otorgadas': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'infanto_adolescente': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'adulto': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'ambos_sexos': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'hombres': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'mujeres': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'participantes': [
                {'label': label, 'valor': _zero_or_format(row[column]) if column < len(row) else '0'}
                for label, column in participantes
            ],
        })
    seccion['tablas'] = [{
        'titulo': 'Consultorías y teleconsultorías otorgadas',
        'filas': [],
        'filas_a06_a3': filas,
        'es_seccion_a06_a3': True,
    }]


def _reemplazar_tabla_a06_e(sections, rows):
    seccion = next(
        (item for item in sections
         if _normalized_text(item['titulo']).startswith('SECCION E')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION E')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    total_row = next(
        (row for row in rows[inicio + 1:fin]
         if _normalized_text(_texto_celda(row, 0)) == 'TOTAL'),
        None,
    )
    if total_row is not None:
        filas.append({
            'un_profesional': _zero_or_format(total_row[1]) if 1 < len(total_row) else '0',
            'dos_profesionales': _zero_or_format(total_row[2]) if 2 < len(total_row) else '0',
            'tres_profesionales': _zero_or_format(total_row[3]) if 3 < len(total_row) else '0',
            'confirmaciones': _zero_or_format(total_row[4]) if 4 < len(total_row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Evaluación y confirmación diagnóstica en APS',
        'filas': [],
        'filas_a06_e': filas,
        'es_seccion_a06_e': True,
    }]


def _reemplazar_tabla_a06_d(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION D')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION D')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 4),
        ('5 - 9 años', 6),
        ('10 - 14 años', 8),
        ('15 - 19 años', 10),
        ('20 - 24 años', 12),
    ]
    filas = []
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        normalized = _normalized_text(actividad)
        if not actividad or normalized in {'ACTIVIDAD', 'TOTAL'}:
            continue
        filas.append({
            'actividad': actividad,
            'ambos_sexos': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'pueblos_originarios': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'migrantes': _zero_or_format(row[15]) if 15 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Planes y evaluaciones del programa',
        'filas': [],
        'filas_a06_d': filas,
        'es_seccion_a06_d': True,
    }]


def _reemplazar_tabla_a06_c(sections, rows):
    for codigo in ('C.1', 'C.2', 'C.3'):
        seccion = next(
            (item for item in sections if _normalized_text(item['titulo']).startswith(f'SECCION {codigo}')),
            None,
        )
        if seccion is None:
            continue
        inicio = next(
            (index for index, row in enumerate(rows)
             if row and _normalized_text(row[0]).startswith(f'SECCION {codigo}')),
            None,
        )
        if inicio is None:
            continue
        fin = next(
            (index for index in range(inicio + 1, len(rows))
             if rows[index] and _es_titulo_seccion(rows[index][0])),
            len(rows),
        )
        if codigo == 'C.1':
            filas = []
            for row in rows[inicio + 1:fin]:
                actividad = _texto_celda(row, 0)
                normalized = _normalized_text(actividad)
                if not actividad or normalized in {'ACTIVIDADES'}:
                    continue
                filas.append({
                    'actividad': actividad,
                    'participantes': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    'reuniones': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'instituciones': _zero_or_format(row[3]) if 3 < len(row) else '0',
                })
            seccion['tablas'] = [{
                'titulo': 'Actividades de coordinación sectorial, intersectorial y comunitaria',
                'filas': [],
                'filas_a06_c1': filas,
                'es_seccion_a06_c1': True,
            }]
        elif codigo == 'C.2':
            filas = []
            for row in rows[inicio + 1:fin]:
                tribunal = _texto_celda(row, 0)
                normalized = _normalized_text(tribunal)
                if not tribunal or normalized in {'TRIBUNALES', 'TOTAL'}:
                    continue
                filas.append({
                    'tribunal': tribunal,
                    'menor_18': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    '18_mas': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'informes': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'profesionales': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'veces': _zero_or_format(row[5]) if 5 < len(row) else '0',
                })
            seccion['tablas'] = [{
                'titulo': 'Informes a tribunales',
                'filas': [],
                'filas_a06_c2': filas,
                'es_seccion_a06_c2': True,
            }]
        else:
            filas = []
            for row in rows[inicio + 1:fin]:
                intersector = _texto_celda(row, 0)
                normalized = _normalized_text(intersector)
                if not intersector or normalized in {'INTERSECTOR', 'TOTAL'}:
                    continue
                filas.append({
                    'intersector': intersector,
                    'menor_18': _zero_or_format(row[1]) if 1 < len(row) else '0',
                    '18_mas': _zero_or_format(row[2]) if 2 < len(row) else '0',
                    'informes': _zero_or_format(row[3]) if 3 < len(row) else '0',
                    'sename': _zero_or_format(row[4]) if 4 < len(row) else '0',
                    'mejor_ninez': _zero_or_format(row[5]) if 5 < len(row) else '0',
                })
            seccion['tablas'] = [{
                'titulo': 'Informes a intersector',
                'filas': [],
                'filas_a06_c3': filas,
                'es_seccion_a06_c3': True,
            }]


def _reemplazar_tabla_a06_l(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION L')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION L')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('5 - 18 años', 4),
        ('19 - 40 años', 6),
        ('41 - 59 años', 8),
        ('60 y más años', 10),
    ]
    filas = []
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        normalized = _normalized_text(actividad)
        if not actividad or normalized in {'TERAPIA ELECTROCONVULSIVA', 'TOTAL'}:
            continue
        filas.append({
            'actividad': actividad,
            'ambos_sexos': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'hombres': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'mujeres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'atencion_abierta': _zero_or_format(row[12]) if 12 < len(row) else '0',
            'atencion_cerrada': _zero_or_format(row[13]) if 13 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Terapia electroconvulsiva',
        'filas': [],
        'filas_a06_l': filas,
        'es_seccion_a06_l': True,
    }]


def _reemplazar_tabla_a06_k1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION K.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION K.1')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        normalized = _normalized_text(actividad)
        if not actividad or normalized in {'ACTIVIDADES', 'TOTAL'}:
            continue
        filas.append({
            'actividad': actividad,
            'participantes': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'reuniones': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'instituciones': _zero_or_format(row[3]) if 3 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Actividades de coordinación en situaciones de emergencia y desastre',
        'filas': [],
        'filas_a06_k1': filas,
        'es_seccion_a06_k1': True,
    }]


def _reemplazar_tabla_a06_h(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION H')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION H')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 4 años', 5),
        ('5 - 9 años', 7),
        ('10 - 14 años', 9),
        ('15 - 19 años', 11),
        ('20 - 24 años', 13),
        ('25 - 29 años', 15),
        ('30 - 34 años', 17),
        ('35 - 39 años', 19),
        ('40 - 44 años', 21),
        ('45 - 49 años', 23),
        ('50 - 54 años', 25),
        ('55 - 59 años', 27),
        ('60 - 64 años', 29),
        ('65 - 69 años', 31),
        ('70 - 74 años', 33),
        ('75 - 79 años', 35),
        ('80 y más años', 37),
    ]
    filas = []
    actividad = ''
    for row in rows[inicio + 1:fin]:
        actividad_fila = _texto_celda(row, 0)
        profesional = _texto_celda(row, 1)
        if _normalized_text(actividad_fila) == 'ACTIVIDAD' and _normalized_text(profesional) == 'PROFESIONAL':
            continue
        if actividad_fila:
            actividad = actividad_fila
        if not profesional:
            continue
        normalized_profesional = _normalized_text(profesional)
        if normalized_profesional == 'TOTAL':
            continue
        filas.append({
            'actividad': actividad,
            'profesional': profesional,
            'ambos_sexos': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'beneficiarios': _zero_or_format(row[39]) if 39 < len(row) else '0',
            'sename': _zero_or_format(row[40]) if 40 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[41]) if 41 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[42]) if 42 < len(row) else '0',
            'migrantes': _zero_or_format(row[43]) if 43 < len(row) else '0',
        })
    actividad_anterior = None
    conteos = {}
    for fila in filas:
        conteos[fila['actividad']] = conteos.get(fila['actividad'], 0) + 1
    for fila in filas:
        if fila['actividad'] != actividad_anterior:
            fila['mostrar_actividad'] = True
            fila['actividad_rowspan'] = conteos[fila['actividad']]
            actividad_anterior = fila['actividad']
        else:
            fila['mostrar_actividad'] = False
            fila['actividad_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Consultas de salud mental por nivel de especialidad',
        'filas': [],
        'filas_a06_h': filas,
        'es_seccion_a06_h': True,
    }]


def _reemplazar_tabla_a06_k(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION K')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION K')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('0 - 9 años', 5),
        ('10 - 19 años', 7),
        ('20 - 59 años', 9),
        ('60 y más años', 11),
    ]
    filas = []
    condicion = ''
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        profesional = _texto_celda(row, 1)
        if _normalized_text(actividad) == 'ACTIVIDAD' and _normalized_text(profesional) == 'PROFESIONAL':
            continue
        if actividad:
            condicion = actividad
        if not profesional:
            continue
        normalized_profesional = _normalized_text(profesional)
        if normalized_profesional == 'TOTAL':
            continue
        filas.append({
            'condicion': condicion,
            'profesional': profesional,
            'ambos_sexos': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
            'atenciones_funcionarios': _zero_or_format(row[13]) if 13 < len(row) else '0',
            'acciones_domicilio': _zero_or_format(row[14]) if 14 < len(row) else '0',
            'acciones_albergue': _zero_or_format(row[15]) if 15 < len(row) else '0',
            'acciones_remotas': _zero_or_format(row[16]) if 16 < len(row) else '0',
            'beneficiarios': _zero_or_format(row[17]) if 17 < len(row) else '0',
            'mejor_ninez': _zero_or_format(row[18]) if 18 < len(row) else '0',
            'sename': _zero_or_format(row[19]) if 19 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[20]) if 20 < len(row) else '0',
            'migrantes': _zero_or_format(row[21]) if 21 < len(row) else '0',
            'trans_masculino': _zero_or_format(row[22]) if 22 < len(row) else '0',
            'trans_femenino': _zero_or_format(row[23]) if 23 < len(row) else '0',
        })
    conteos = {}
    for fila in filas:
        conteos[fila['condicion']] = conteos.get(fila['condicion'], 0) + 1
    condicion_anterior = None
    for fila in filas:
        if fila['condicion'] != condicion_anterior:
            fila['mostrar_condicion'] = True
            fila['condicion_rowspan'] = conteos[fila['condicion']]
            condicion_anterior = fila['condicion']
        else:
            fila['mostrar_condicion'] = False
            fila['condicion_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Emergencias y desastres',
        'filas': [],
        'filas_a06_k': filas,
        'es_seccion_a06_k': True,
    }]


def _reemplazar_tabla_a06_i(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION I')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION I')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 1:fin]:
        rango = _texto_celda(row, 0)
        normalized = _normalized_text(rango)
        if not rango or normalized.startswith(('RANGO ETARIO', '*NO INCLUIDOS')):
            continue
        filas.append({
            'rango_etario': rango,
            'domicilio_total': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'domicilio_funcionario': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'domicilio_profesional': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'domicilio_tecnico': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'domicilio_administrativo': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'domicilio_otro': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'compra_servicio': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'rescate_establecimiento': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'rescate_compra_servicio': _zero_or_format(row[8]) if 8 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Rescate de pacientes',
        'filas': [],
        'filas_a06_i': filas,
        'es_seccion_a06_i': True,
    }]


def _reemplazar_tabla_a06_j(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION J')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION J')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 1:fin]:
        tramo = _texto_celda(row, 0)
        if not tramo:
            continue
        normalized = _normalized_text(tramo)
        if normalized.startswith('TIEMPOS DE ESPERA ENTRE'):
            continue
        filas.append({
            'tramo': tramo,
            'dias': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'personas': _zero_or_format(row[2]) if 2 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Tiempos de espera',
        'filas': [],
        'filas_a06_j': filas,
        'es_seccion_a06_j': True,
    }]


def _reemplazar_tabla_a06_b4(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION B.4')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION B.4')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    for row in rows[inicio + 1:fin]:
        dispositivo = _texto_celda(row, 0)
        if not dispositivo:
            continue
        normalized = _normalized_text(dispositivo)
        if normalized in {'TIPO DE DISPOSITIVO'}:
            continue
        filas.append({
            'dispositivo': dispositivo,
            'atendidas_menor_20': _zero_or_format(row[1]) if 1 < len(row) else '0',
            'atendidas_20_mas': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'estada_menor_20': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'estada_20_mas': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'egresos_menor_20': _zero_or_format(row[5]) if 5 < len(row) else '0',
            'egresos_20_mas': _zero_or_format(row[6]) if 6 < len(row) else '0',
            'espera_menor_20': _zero_or_format(row[7]) if 7 < len(row) else '0',
            'espera_20_mas': _zero_or_format(row[8]) if 8 < len(row) else '0',
        })
    seccion['tablas'] = [{
        'titulo': 'Dispositivos de salud mental',
        'filas': [],
        'filas_a06_b4': filas,
        'es_seccion_a06_b4': True,
    }]


def _reemplazar_tabla_a06_b3(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION B.3')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION B.3')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    rangos = [
        ('5 - 9 años', 5),
        ('10 - 14 años', 7),
        ('15 - 19 años', 9),
        ('20 - 24 años', 11),
        ('25 - 29 años', 13),
        ('30 - 34 años', 15),
        ('35 - 39 años', 17),
        ('40 - 44 años', 19),
        ('45 - 49 años', 21),
        ('50 - 54 años', 23),
        ('55 - 59 años', 25),
        ('60 - 64 años', 27),
        ('65 - 69 años', 29),
        ('70 - 74 años', 31),
        ('75 - 79 años', 33),
        ('80 y más años', 35),
    ]
    filas = []
    condicion = ''
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        profesional = _texto_celda(row, 1)
        if actividad:
            condicion = actividad
        if not profesional:
            continue
        filas.append({
            'condicion': condicion,
            'subcondicion': profesional,
            'ambos_sexos': _zero_or_format(row[2]) if 2 < len(row) else '0',
            'hombres': _zero_or_format(row[3]) if 3 < len(row) else '0',
            'mujeres': _zero_or_format(row[4]) if 4 < len(row) else '0',
            'pueblos_originarios': _zero_or_format(row[37]) if 37 < len(row) else '0',
            'migrantes': _zero_or_format(row[38]) if 38 < len(row) else '0',
            'rangos': [
                {
                    'rango_etario': label,
                    'hombres': _zero_or_format(row[column]) if column < len(row) else '0',
                    'mujeres': _zero_or_format(row[column + 1]) if column + 1 < len(row) else '0',
                }
                for label, column in rangos
            ],
        })
    conteos = {}
    for fila in filas:
        conteos[fila['condicion']] = conteos.get(fila['condicion'], 0) + 1
    condicion_anterior = None
    for fila in filas:
        if fila['condicion'] != condicion_anterior:
            fila['mostrar_condicion'] = True
            fila['condicion_rowspan'] = conteos[fila['condicion']]
            condicion_anterior = fila['condicion']
        else:
            fila['mostrar_condicion'] = False
            fila['condicion_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Actividades de psiquiatría forense',
        'filas': [],
        'filas_a06_b3': filas,
        'es_seccion_a06_b3': True,
    }]


def _reemplazar_tabla_a06_b1(sections, rows):
    seccion = next(
        (item for item in sections if _normalized_text(item['titulo']).startswith('SECCION B.1')),
        None,
    )
    if seccion is None:
        return
    inicio = next(
        (index for index, row in enumerate(rows)
         if row and _normalized_text(row[0]).startswith('SECCION B.1')),
        None,
    )
    if inicio is None:
        return
    fin = next(
        (index for index in range(inicio + 1, len(rows))
         if rows[index] and _es_titulo_seccion(rows[index][0])),
        len(rows),
    )
    filas = []
    condicion = ''
    for row in rows[inicio + 1:fin]:
        actividad = _texto_celda(row, 0)
        profesional = _texto_celda(row, 1)
        if _normalized_text(actividad) == 'ACTIVIDAD' and _normalized_text(profesional) == 'PROFESIONAL':
            continue
        if actividad:
            condicion = actividad
        if not profesional:
            continue
        filas.append({
            'condicion': condicion,
            'subcondicion': profesional,
            'total': _zero_or_format(row[2]) if 2 < len(row) else '0',
        })
    conteos = {}
    for fila in filas:
        conteos[fila['condicion']] = conteos.get(fila['condicion'], 0) + 1
    condicion_anterior = None
    for fila in filas:
        if fila['condicion'] != condicion_anterior:
            fila['mostrar_condicion'] = True
            fila['condicion_rowspan'] = conteos[fila['condicion']]
            condicion_anterior = fila['condicion']
        else:
            fila['mostrar_condicion'] = False
            fila['condicion_rowspan'] = 1
    seccion['tablas'] = [{
        'titulo': 'Actividades grupales',
        'filas': [],
        'filas_a06_b1': filas,
        'es_seccion_a06_b1': True,
    }]


def _sum_columns(row, columns):
    values = []
    for index in columns:
        if index < len(row):
            value = _number(row[index])
            if value is not None:
                values.append(value)
    if not values:
        return None
    return sum(values, Decimal('0'))


def _format_number(value):
    if value is None:
        return None
    normalized = value.normalize()
    return format(normalized, 'f')
