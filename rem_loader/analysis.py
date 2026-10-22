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


def _sex_columns(rows, age_groups, age_row_index):
    if not age_groups or age_row_index is None:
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
    for row_index in range(age_row_index, min(age_row_index + 3, len(rows))):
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
                'total_rango': _format_number(total) if total is not None else '—',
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
        display_value = _format_number(value) if value is not None else '—'
        additional_row[column['key']] = display_value
        additional_row['valores_columnas'].append(display_value)

    return {
        'titulo': 'Lugar del control, según edad',
        'filas': table_rows,
        'lugares_control': lugares_control,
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
            values[column['key']] = _format_number(value) if value is not None else '—'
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
                if demographic_totals[column['key']] is not None else '—'
            )
            for column in demographic_columns
        ],
        'total_establecimientos': (
            _format_number(total_establishments)
            if total_establishments is not None else '—'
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
                    else '—'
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
                else '—'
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
        total_values = {key: '—' for key, _, _ in column_definitions}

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
        additional_columns = [
            ('vph_convencional_trans', 'VPH informado en trans masculino', 6),
            ('tamizaje_priorizado', 'Total exámenes tamizaje priorizado', 13),
            ('vph_autotoma_trans', 'Total VPH autotoma en trans masculino', 12),
        ]
        column_groups = [
            ('VPH convencional', conventional_columns),
            ('VPH Autotoma', autotoma_columns),
        ]
        title = 'VPH convencional y autotoma según rango etario'
    else:
        result_columns = [
            ('vph_informado_negativo', 'VPH (-)', 2),
            ('vph_informado_16', 'VPH 16 (+)', 3),
            ('vph_informado_18', 'VPH 18 (+)', 4),
            ('vph_informado_ar', 'VPH AR* (+)', 5),
        ]
        additional_columns = [
            ('examenes_procesados', 'Total de exámenes procesados', 1),
            ('vph_informado_trans', 'Total VPH informados en trans masculino', 6),
            ('vph_autotoma_informado', 'Total examen VPH autotoma informado', 7),
            ('tamizaje_priorizado', 'Total de exámenes tamizaje priorizado', 8),
        ]
        column_groups = [('VPH informados', result_columns)]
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
                if value_at(row, column) is not None else '—'
                for key, _, column in column_definitions
            }
            continue
        if not _es_etiqueta_edad(age_label):
            continue

        values = [
            _format_number(value_at(row, column))
            if value_at(row, column) is not None else '—'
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
        total_values = {key: '—' for key, _, _ in column_definitions}

    serialized_columns = [
        {'key': key, 'label': label}
        for key, label, _ in column_definitions
    ]
    serialized_groups = []
    column_offset = 0
    for label, group_columns in column_groups:
        serialized_groups.append({
            'label': label,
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
        )
        if age_row_index is not None:
            age_ranges.extend(group['label'] for group in age_groups)

        additional_columns = (
            _section_a_additional_columns(header_row) if is_section_a else []
        )
        if is_section_a:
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
                        _format_number(value) if value is not None else '—'
                    )
                    additional_row[column['key']] = value_display
                    additional_row['valores_columnas'].append(value_display)
                additional_rows.append(additional_row)
            if demographic_columns['pueblos_originarios'] or demographic_columns['migrantes']:
                demographic_rows.append({
                    'tipo_control': label_value or '—',
                    'profesional': professional_value,
                    'pueblos_originarios': _format_number(originario) if originario is not None else '—',
                    'migrantes': _format_number(migrantes) if migrantes is not None else '—',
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
                        'tipo_control': label_value or '—',
                        'profesional': professional_value,
                        'total': _format_number(total),
                        'rango_etario': group['label'],
                        'total_rango': _format_number(age_total) if age_total is not None else '—',
                        'tiene_desglose_sexo_etario': bool(age_sexes),
                        'masculino_rango': _format_number(male_range) if male_range is not None else None,
                        'femenino_rango': _format_number(female_range) if female_range is not None else None,
                        'masculino_total': (
                            _format_number(_number(row[overall_sex_columns['masculino']]))
                            if not is_section_a and not is_section_b and not is_section_c
                            and 'masculino' in overall_sex_columns
                            and overall_sex_columns['masculino'] < len(row)
                            and _number(row[overall_sex_columns['masculino']]) is not None
                            else None
                        ),
                        'femenino_total': (
                            _format_number(_number(row[overall_sex_columns['femenino']]))
                            if not is_section_a and not is_section_b and not is_section_c
                            and 'femenino' in overall_sex_columns
                            and overall_sex_columns['femenino'] < len(row)
                            and _number(row[overall_sex_columns['femenino']]) is not None
                            else None
                        ),
                    })
            else:
                table_rows.append({
                    'tipo_control': label_value or '—',
                    'profesional': professional_value,
                    'total': _format_number(total),
                    'rango_etario': 'Sin desglose etario',
                    'total_rango': '—',
                    'tiene_desglose_sexo_etario': False,
                    'masculino_rango': None,
                    'femenino_rango': None,
                    'masculino_total': None,
                    'femenino_total': None,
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
                'filas': table_rows,
                'desglose_demografico': demographic_rows,
                'columnas_adicionales': [
                    {'key': column['key'], 'label': column['label']}
                    for column in additional_columns
                ],
                'filas_adicionales': additional_rows,
                'es_seccion_f': is_section_f,
            })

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
                'total_rango': '—',
                'pueblos_originarios': '—',
                'migrantes': '—',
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
    if 'REM-A03' in _normalized_text(str(title or '')):
        for prefijo in (
            'SECCION A.1', 'SECCION A.2', 'SECCION A.3',
            'SECCION A.4', 'SECCION A.5', 'SECCION A.6',
        ):
            _reemplazar_tabla_a03(sections, rows, prefijo)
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
                'pueblos_originarios': '—',
                'migrantes': '—',
            })
    if filas:
        tabla = seccion['tablas'][0] if seccion['tablas'] else {
            'titulo': seccion['titulo'],
            'desglose_demografico': [], 'columnas_adicionales': [],
            'filas_adicionales': [], 'es_seccion_f': False,
        }
        tabla['filas'] = filas
        seccion['tablas'] = [tabla]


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
    for row in bloque:
        for i, v in enumerate(row):
            texto = _normalized_text(v)
            if texto == 'PUEBLOS ORIGINARIOS':
                col_pueblos = i
            elif texto == 'MIGRANTES':
                col_migrantes = i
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
                    'pueblos_originarios': _format_number(pueblos) or '—',
                    'migrantes': _format_number(migrantes) or '—',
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
                    'pueblos_originarios': _format_number(pueblos) or '—',
                    'migrantes': _format_number(migrantes) or '—',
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
                'pueblos_originarios': _format_number(pueblos) or '—',
                'migrantes': _format_number(migrantes) or '—',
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
                'pueblos_originarios': '—',
                'migrantes': '—',
            })
    if filas:
        tabla = seccion['tablas'][0] if seccion['tablas'] else {
            'titulo': seccion['titulo'],
            'desglose_demografico': [], 'columnas_adicionales': [],
            'filas_adicionales': [], 'es_seccion_f': False,
        }
        tabla['filas'] = filas
        seccion['tablas'] = [tabla]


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
