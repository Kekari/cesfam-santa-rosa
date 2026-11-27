from io import BytesIO
from decimal import Decimal

from django.contrib.auth.models import User
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.urls import reverse
from openpyxl import Workbook

from accounts.models import PerfilUsuario
from metas.models import IndicadorMeta, MetaSanitaria, ProgramaSalud
from .analysis import listar_hojas_rem, parsear_hoja_rem
from .models import ArchivoREM, RegistroMedicionREM


def crear_planilla_rem(
    total=10,
    edad_0_4=4,
    edad_5_9=6,
    sheet_name='A01',
    control_preconcepcional=False,
    include_section_b=False,
    include_section_c=False,
    include_section_d=False,
    include_section_e=False,
    include_section_f=False,
    include_section_g=False,
    include_section_h=False,
):
    workbook = Workbook()
    hoja = workbook.active
    hoja.title = sheet_name
    hoja['A6'] = 'REM-A01. CONTROLES DE SALUD'
    hoja['A8'] = 'SECCIÓN A: CONTROLES DE SALUD SEXUAL Y REPRODUCTIVA'
    hoja['A9'] = 'TIPO DE CONTROL'
    hoja['B9'] = 'PROFESIONAL'
    hoja['C9'] = 'TOTAL'
    hoja['D9'] = 'RANGO ETARIO'
    hoja['U9'] = 'Sexo'
    hoja['W9'] = 'Control con pareja, familiar u otro'
    hoja['X9'] = 'Control de diada con presencia del padre'
    hoja['Y9'] = 'Espacios Amigables/ Adolescentes'
    hoja['Z9'] = 'SENAME/ Servicio Nacional de Reinserción social Juvenil'
    hoja['AA9'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
    hoja['AB9'] = 'Pueblos Originarios'
    hoja['AC9'] = 'Migrantes'
    hoja['AD9'] = 'Personas con discapacidad'
    hoja['D10'] = 'Menos de 4 años'
    hoja['E10'] = '5 - 9 años'
    hoja['F10'] = '80 y más años'
    hoja['U10'] = 'Hombres'
    hoja['V10'] = 'Mujeres'
    hoja['A11'] = 'Preconcepcional' if control_preconcepcional else 'Control preventivo'
    hoja['B11'] = 'Profesional'
    hoja['C11'] = total
    hoja['D11'] = edad_0_4
    hoja['E11'] = edad_5_9
    hoja['F11'] = 0
    hoja['U11'] = 4
    hoja['V11'] = total - 4
    for column, value in zip(['W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'], range(10, 18)):
        hoja[f'{column}11'] = value
    hoja['B12'] = 'Matrona/ón'
    hoja['C12'] = 8
    hoja['D12'] = 3
    hoja['E12'] = 5
    hoja['F12'] = 0
    hoja['U12'] = 3
    hoja['V12'] = 5
    for column, value in zip(['W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'], range(20, 28)):
        hoja[f'{column}12'] = value
    hoja['A13'] = 'Control odontológico'
    hoja['B13'] = 'Dentista'
    hoja['C13'] = 5
    hoja['D13'] = 2
    hoja['E13'] = 3
    hoja['F13'] = 0
    hoja['U13'] = 2
    hoja['V13'] = 3
    for column, value in zip(['W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'], range(30, 38)):
        hoja[f'{column}13'] = value
    if include_section_b:
        hoja['A15'] = 'SECCIÓN B: CONTROLES DE SALUD SEGÚN CICLO VITAL'
        hoja['A16'] = 'TIPO DE CONTROL'
        hoja['B16'] = 'PROFESIONAL'
        hoja['C16'] = 'TOTAL'
        hoja['F16'] = 'RANGO ETARIO'
        hoja['AI16'] = 'Control con Presencia del Padre'
        hoja['AK16'] = 'SENAME/ Servicio Nacional de Reinserción social Juvenil'
        hoja['AL16'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
        hoja['AM16'] = 'Pueblos Originarios'
        hoja['AN16'] = 'Migrantes'
        hoja['C17'] = 'Ambos Sexos'
        hoja['D17'] = 'Hombres'
        hoja['E17'] = 'Mujeres'
        hoja['F17'] = 'Menos de 1 mes'
        hoja['G17'] = '1 mes'
        hoja['H17'] = '2 meses'
        hoja['I17'] = '80 y más años'
        hoja['AI17'] = 'Menor 1 año'
        hoja['AJ17'] = '1 año a 3 años 11 meses 29 días'
        hoja['A18'] = 'De salud'
        hoja['B18'] = 'Médico/a'
        hoja['C18'] = 3
        hoja['D18'] = 1
        hoja['E18'] = 2
        hoja['F18'] = 0
        hoja['G18'] = 1
        hoja['H18'] = 1
        hoja['I18'] = 1
        hoja['AI18'] = 4
        hoja['AJ18'] = 5
        hoja['AK18'] = 6
        hoja['AL18'] = 7
        hoja['AM18'] = 8
        hoja['AN18'] = 9
    if include_section_c:
        hoja['A15'] = 'SECCIÓN C: CONTROLES SEGÚN PROBLEMA DE SALUD'
        hoja['A16'] = 'TIPO DE CONTROL'
        hoja['B16'] = 'PROFESIONAL'
        hoja['C16'] = 'TOTAL'
        hoja['F16'] = 'RANGO ETARIO Y SEXO'
        hoja['AN16'] = 'Pueblos Originarios'
        hoja['AO16'] = 'Migrantes'
        hoja['AP16'] = 'Extensión Horaria (PRAPS)'
        hoja['F17'] = '0 - 4 años'
        hoja['H17'] = '5 - 9 años'
        hoja['C18'] = 'Ambos Sexos'
        hoja['D18'] = 'Hombres'
        hoja['E18'] = 'Mujeres'
        for column, label in zip('FGHI', ['Hombres', 'Mujeres', 'Hombres', 'Mujeres']):
            hoja[f'{column}18'] = label
        hoja['A19'] = 'Control cardiovascular'
        hoja['B19'] = 'Médico/a'
        hoja['C19'] = 10
        hoja['D19'] = 4
        hoja['E19'] = 6
        hoja['F19'] = 1
        hoja['G19'] = 2
        hoja['H19'] = 3
        hoja['I19'] = 4
        hoja['AN19'] = 5
        hoja['AO19'] = 2
        hoja['AP19'] = 7
    if include_section_d:
        hoja['A15'] = (
            'SECCIÓN D: CONTROL DE SALUD INTEGRAL DE ADOLESCENTES '
            '(incluidos en sección B)'
        )
        hoja['A16'] = 'LUGAR DEL CONTROL, SEGÚN EDAD'
        hoja['C16'] = '10 - 14 años'
        hoja['F16'] = '15 - 19 años'
        hoja['I16'] = 'Pueblos Originarios'
        hoja['J16'] = 'Migrantes'
        hoja['K16'] = 'SENAME/ Servicio Nacional de Reinserción social Juvenil'
        hoja['L16'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
        hoja['C17'] = 'Ambos Sexos'
        hoja['D17'] = 'Hombres'
        hoja['E17'] = 'Mujeres'
        hoja['F17'] = 'Ambos Sexos'
        hoja['G17'] = 'Hombres'
        hoja['H17'] = 'Mujeres'
        hoja['A18'] = 'En Espacio Amigable'
        hoja['A19'] = 'En otros espacios del Establecimiento de Salud'
        hoja['A20'] = 'En Establecimientos Educacionales'
        hoja['A21'] = 'En otros lugares fuera del Establecimiento de Salud'
        hoja['A22'] = 'TOTAL'
        for row_number, values in zip(
            range(18, 22),
            (
                [4, 2, 2, 6, 2, 4],
                [24, 6, 18, 20, 5, 15],
                [8, 2, 6, 6, 1, 5],
                [0, 0, 0, 0, 0, 0],
            ),
        ):
            for column, value in zip('CDEFGH', values):
                hoja[f'{column}{row_number}'] = value
        for column, value in zip('CDEFGHIJKL', [36, 10, 26, 32, 8, 24, 8, 1, 0, 2]):
            hoja[f'{column}22'] = value
    if include_section_e:
        hoja['A15'] = (
            'SECCIÓN E: CONTROLES INDIVIDUALES DE SALUD EN '
            'ESTABLECIMIENTOS EDUCACIONALES'
        )
        hoja['A16'] = 'CURSO'
        hoja['B16'] = 'TOTAL'
        hoja['E16'] = 'Gestión de casos'
        hoja['G16'] = 'Planificación Intervención educativa'
        hoja['J16'] = 'Pueblos Originarios'
        hoja['K16'] = 'Migrantes'
        hoja['L16'] = 'SENAME/ Servicio Nacional de Reinserción social Juvenil'
        hoja['M16'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
        for column, label in zip(
            'EFGHI',
            (
                'Total casos gestionados',
                'Casos pesquisados con riesgo',
                'Diagnóstico participativo',
                'Número de problemáticas intervenidas',
                'Intervenciones educativas finalizadas',
            ),
        ):
            hoja[f'{column}17'] = label
        for row_number, course, values in zip(
            range(18, 23),
            (
                'Kínder',
                'Primero básico',
                'Segundo básico',
                'Tercero básico',
                'Cuarto básico',
            ),
            (
                [20, 4, 3, 2, 1, 1, 0, 1, 0, 2],
                [30, 5, 4, 3, 2, 2, 1, 0, 1, 0],
                [25, 3, 2, 1, 1, 0, 1, 1, 1, 1],
                [18, 2, 1, 1, 0, 0, 0, 0, 1, 0],
                [12, 1, 1, 0, 1, 1, 0, 1, 0, 0],
            ),
        ):
            hoja[f'A{row_number}'] = course
            for column, value in zip('BEFGHIJKLM', values):
                hoja[f'{column}{row_number}'] = value
        hoja['A23'] = 'Total de Establecimientos Educacionales'
        hoja['B23'] = 4
    if include_section_f:
        hoja['A15'] = (
            'SECCIÓN F: CONTROLES INTEGRALES DE PERSONAS CON CONDICIONES '
            'CRÓNICAS (incluidos en Secciones B y C)'
        )
        hoja['A16'] = 'TIPO DE CONTROL'
        hoja['B16'] = 'TOTAL'
        hoja['E16'] = 'RANGO ETARIO Y SEXO'
        for column, label in zip(('AG', 'AH'), ('Migrantes', 'Pueblos Originarios')):
            hoja[f'{column}16'] = label
        age_labels = [
            '15 - 19 años', '20 - 24 años', '25 - 29 años', '30 - 34 años',
            '35 - 39 años', '40 - 44 años', '45 - 49 años', '50 - 54 años',
            '55 - 59 años', '60 - 64 años', '65 - 69 años', '70 - 74 años',
            '75 - 79 años', '80 y más años',
        ]
        for age_index, age_label in enumerate(age_labels):
            age_column = 5 + age_index * 2
            hoja.cell(row=17, column=age_column, value=age_label)
            hoja.cell(row=18, column=age_column, value='Hombres')
            hoja.cell(row=18, column=age_column + 1, value='Mujeres')
        hoja['B17'] = 'Ambos Sexos'
        hoja['C17'] = 'Hombres'
        hoja['D17'] = 'Mujeres'
        for row_number, label, total, male, female, migrants, indigenous in (
            (19, 'Control integral con riesgo leve (G1)', 0, 0, 0, 2, 3),
            (20, 'Control integral con riesgo alto (G3)', 5, 2, 3, 4, 6),
        ):
            hoja[f'A{row_number}'] = label
            hoja[f'B{row_number}'] = total
            hoja[f'C{row_number}'] = male
            hoja[f'D{row_number}'] = female
            hoja[f'AG{row_number}'] = migrants
            hoja[f'AH{row_number}'] = indigenous
            hoja.cell(row=row_number, column=5, value=male)
            hoja.cell(row=row_number, column=6, value=female)
    if include_section_g:
        hoja['A15'] = (
            'SECCIÓN G. PROGRAMA DE CANCER DE CUELLO UTERINO: PAP TOMADOS '
            'E INFORMADOS SEGÚN RESULTADOS Y GRUPOS DE EDAD'
        )
        hoja['A16'] = 'RANGO ETARIO (en años)'
        hoja['B16'] = 'PAP TOMADOS E INFORMADOS SEGÚN RESULTADO'
        hoja['L16'] = 'Total PAP informados en trans masculino'
        hoja['B17'] = 'TOTAL'
        hoja['C17'] = 'Normales'
        hoja['D17'] = 'Inadecuados y atípicos'
        hoja['F17'] = 'Positivos'
        for column, label in zip(
            'DEFGHIJK',
            (
                'Inadecuados',
                'Atípicos',
                'HPV',
                'NIE I',
                'NIE II',
                'NIE III',
                'Ca. Inv. (Epidermoide)',
                'Ca. Inv. (Adenocarcinoma)',
            ),
        ):
            hoja[f'{column}18'] = label
        for row_number, label, values in (
            (19, 'Menor de 25 años', [8, 7, 0, 0, 1, 0, 0, 0, 0, 0, 0]),
            (20, '25 a 29 años', [13, 11, 1, 1, 0, 0, 0, 1, 0, 0, 2]),
            (21, 'TOTAL', [21, 18, 1, 1, 1, 0, 1, 0, 0, 0, 2]),
        ):
            hoja[f'A{row_number}'] = label
            for column, value in zip('BCDEFGHIJKL', values):
                hoja[f'{column}{row_number}'] = value
        hoja['A22'] = (
            'SECCIÓN G.1 PROGRAMA DE CANCER DE CUELLO UTERINO: '
            'RESULTADOS DE PAP INFORMADOS SEGÚN GRUPOS DE EDAD'
        )
        hoja['A23'] = 'RANGO ETARIO (en años)'
        hoja['B23'] = 'RESULTADOS DE PAP INFORMADOS'
        hoja['L23'] = 'Total PAP informados en trans masculino'
        hoja['B24'] = 'TOTAL'
        hoja['C24'] = 'Normales'
        hoja['D24'] = 'Inadecuados y atípicos'
        hoja['F24'] = 'Positivos'
        for column, label in zip(
            'DEFGHIJK',
            (
                'Inadecuados',
                'Atípicos',
                'HPV',
                'NIE I',
                'NIE II',
                'NIE III',
                'Ca. Inv. (Epidermoide)',
                'Ca. Inv. (Adenocarcinoma)',
            ),
        ):
            hoja[f'{column}25'] = label
        hoja['A26'] = 'Menor de 25 años'
        for column, value in zip('BCDEFGHIJKL', [4, 3, 0, 0, 1, 0, 0, 0, 0, 0, 2]):
            hoja[f'{column}26'] = value
        hoja['A27'] = 'TOTAL'
        for column, value in zip('BCDEFGHIJKL', [4, 3, 0, 0, 1, 0, 0, 0, 0, 0, 2]):
            hoja[f'{column}27'] = value
        hoja['A28'] = (
            'SECCIÓN G.2 PROGRAMA DE CANCER DE CUELLO UTERINO: '
            'RESULTADOS DE PAP INFORMADOS SEGÚN GRUPOS DE EDAD'
        )
        hoja['A29'] = 'RANGO ETARIO (en años)'
        hoja['B29'] = 'RESULTADOS DE PAP INFORMADOS'
        hoja['L29'] = 'Total PAP informados en trans masculino'
        hoja['B30'] = 'TOTAL'
        hoja['C30'] = 'Normales'
        hoja['D30'] = 'Inadecuados y atípicos'
        hoja['F30'] = 'Positivos'
        for column, label in zip(
            'DEFGHIJK',
            (
                'Inadecuados',
                'Atípicos',
                'HPV',
                'NIE I',
                'NIE II',
                'NIE III',
                'Ca. Inv. (Epidermoide)',
                'Ca. Inv. (Adenocarcinoma)',
            ),
        ):
            hoja[f'{column}31'] = label
        hoja['A32'] = 'Menor de 25 años'
        for column, value in zip('BCDEFGHIJKL', [5, 4, 1, 0, 0, 1, 0, 0, 0, 1, 3]):
            hoja[f'{column}32'] = value
        hoja['A33'] = 'TOTAL'
        for column, value in zip('BCDEFGHIJKL', [5, 4, 1, 0, 0, 1, 0, 0, 0, 1, 3]):
            hoja[f'{column}33'] = value
    if include_section_h:
        hoja['A15'] = (
            'SECCIÓN H. PROGRAMA DE CANCER DE CUELLO UTERINO: VPH TOMADOS '
            'E INFORMADOS SEGÚN RESULTADOS Y GRUPOS DE EDAD'
        )
        hoja['A16'] = 'RANGO ETARIO (en años)'
        hoja['B16'] = 'TOTAL EXAMEN VPH CONVENCIONAL'
        hoja['C16'] = 'VPH CONVENCIONAL'
        hoja['G16'] = 'Total VPH informados en trans masculino'
        hoja['H16'] = 'Total Exámen Autotoma de VPH'
        hoja['I16'] = 'VPH AUTOTOMA'
        hoja['M16'] = 'Total VPH autotoma en trans masculino informados'
        hoja['N16'] = 'Total de examenes tamizaje priorizado'
        hoja['C17'] = 'VPH (-)'
        hoja['D17'] = 'Positivos'
        hoja['I17'] = 'VPH (-)'
        hoja['J17'] = 'Positivos'
        for column, label in zip('DEF', ('VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)')):
            hoja[f'{column}18'] = label
        for column, label in zip('JKL', ('VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)')):
            hoja[f'{column}18'] = label
        for row_number, age, values in (
            (19, '30 a 34 años', [4, 3, 0, 0, 1, 1, 0, 0, 0, 1, 0, 0, 0]),
            (20, '35 a 39 años', [2, 0, 1, 0, 1, 2, 0, 1, 1, 0, 0, 1, 2]),
            (21, 'TOTAL', [6, 3, 1, 0, 2, 3, 0, 1, 1, 1, 0, 1, 2]),
        ):
            hoja[f'A{row_number}'] = age
            for column, value in zip('BCDEFGHIJKLMN', values):
                hoja[f'{column}{row_number}'] = value
        for title_row, subsection, label, first_values, second_values, totals in (
            (
                23,
                'H.1',
                'VPH INFORMADOS, SEGÚN GRUPOS DE EDAD',
                [20, 4, 3, 2, 1, 5, 6, 7],
                [10, 2, 1, 1, 0, 2, 3, 4],
                [30, 6, 4, 3, 1, 7, 9, 11],
            ),
            (
                31,
                'H.2',
                'VPH INFORMADOS SEGÚN GRUPOS DE EDAD',
                [8, 2, 1, 0, 1, 3, 4, 5],
                [12, 4, 0, 2, 2, 1, 2, 3],
                [20, 6, 1, 2, 3, 4, 6, 8],
            ),
        ):
            hoja[f'A{title_row}'] = (
                f'SECCIÓN {subsection} PROGRAMA DE CANCER DE CUELLO UTERINO: '
                f'{label}'
            )
            header_row = title_row + 1
            hoja[f'A{header_row}'] = 'RANGO ETARIO (en años)'
            hoja[f'B{header_row}'] = 'TOTAL DE EXAMENES PROCESADOS'
            hoja[f'C{header_row}'] = 'RESULTADOS DE VPH INFORMADOS'
            hoja[f'G{header_row}'] = 'Total VPH informados en trans masculino'
            hoja[f'H{header_row}'] = 'Total examen VPH autotoma informado'
            hoja[f'I{header_row}'] = 'Total de examenes tamizaje priorizado'
            hoja[f'C{header_row + 1}'] = 'VPH (-)'
            hoja[f'D{header_row + 1}'] = 'Positivos'
            for column, label in zip(
                'DEF',
                ('VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)'),
            ):
                hoja[f'{column}{header_row + 2}'] = label
            for row_number, age, values in (
                (header_row + 3, '30 a 34 años', first_values),
                (header_row + 4, '35 a 39 años', second_values),
                (header_row + 5, 'TOTAL', totals),
            ):
                hoja[f'A{row_number}'] = age
                for column, value in zip('BCDEFGHI', values):
                    hoja[f'{column}{row_number}'] = value
    workbook.create_sheet('NOMBRE')

    content = BytesIO()
    workbook.save(content)
    workbook.close()
    return content.getvalue()


class REMWorkbookAnalysisTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(username='rem_analyst', password='password123')
        self.archives = []
        self.client.force_login(self.user)

    def tearDown(self):
        for archive in self.archives:
            archive.archivo.delete(save=False)

    def crear_archivo(
        self,
        month,
        total,
        sheet_name='A01',
        control_preconcepcional=False,
        include_section_b=False,
        include_section_c=False,
        include_section_d=False,
        include_section_e=False,
        include_section_f=False,
        include_section_g=False,
        include_section_h=False,
    ):
        archive = ArchivoREM.objects.create(
            archivo=SimpleUploadedFile(
                f'rem-{month}.xlsx',
                crear_planilla_rem(
                    total=total,
                    sheet_name=sheet_name,
                    control_preconcepcional=control_preconcepcional,
                    include_section_b=include_section_b,
                    include_section_c=include_section_c,
                    include_section_d=include_section_d,
                    include_section_e=include_section_e,
                    include_section_f=include_section_f,
                    include_section_g=include_section_g,
                    include_section_h=include_section_h,
                ),
                content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            ),
            nombre_original=f'rem-{month}.xlsx',
            ano=2026,
            mes=month,
            serie='REM Serie A',
            subido_por=self.user,
        )
        self.archives.append(archive)
        return archive

    def test_lists_only_sheet_codes_and_extracts_section_age_and_demographic_values(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A01'
        hoja['A6'] = 'REM-A01. CONTROLES DE SALUD'
        hoja['A8'] = 'SECCIÓN A: CONTROLES'
        hoja['A9'] = 'TIPO DE CONTROL'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['D9'] = 'RANGO ETARIO'
        hoja['F9'] = 'Pueblos Originarios'
        hoja['G9'] = 'Migrantes'
        hoja['D10'] = '0 - 4 años'
        hoja['E10'] = '5 - 9 años'
        hoja['A11'] = 'Control preventivo'
        hoja['B11'] = 'Profesional'
        hoja['C11'] = 10
        hoja['D11'] = 4
        hoja['E11'] = 6
        hoja['F11'] = 2
        hoja['G11'] = 1
        hoja['B12'] = 'Matrona/ón'
        hoja['C12'] = 8
        hoja['D12'] = 3
        hoja['E12'] = 5
        hoja['F12'] = 3
        hoja['G12'] = 2
        hoja['A13'] = 'Control odontológico'
        hoja['B13'] = 'Dentista'
        hoja['C13'] = 5
        hoja['D13'] = 2
        hoja['E13'] = 3
        hoja['F13'] = 1
        hoja['G13'] = 0
        workbook.create_sheet('NOMBRE')

        self.assertEqual([item['nombre'] for item in listar_hojas_rem(workbook)], ['A01'])
        detalle = parsear_hoja_rem(hoja, rango_etario='5 - 9 años')
        self.assertEqual(detalle['secciones'][0]['titulo'], 'SECCIÓN A: CONTROLES')
        fila = detalle['secciones'][0]['tablas'][0]['filas'][0]
        self.assertEqual(fila['tipo_control'], 'Control preventivo')
        self.assertEqual(fila['total'], '10')
        self.assertEqual(fila['rango_etario'], '5 - 9 años')
        self.assertEqual(fila['total_rango'], '6')
        self.assertNotIn('pueblos_originarios', fila)
        self.assertNotIn('migrantes', fila)
        self.assertEqual(
            detalle['tipos_control'],
            ['Control preventivo', 'Control odontológico'],
        )
        filas = detalle['secciones'][0]['tablas'][0]['filas']
        control_matrone = next(fila for fila in filas if fila['profesional'] == 'Matrona/ón')
        self.assertEqual(control_matrone['tipo_control'], 'Control preventivo')
        desglose = detalle['secciones'][0]['tablas'][0]['desglose_demografico']
        preventivo_profesional = next(
            fila for fila in desglose if fila['profesional'] == 'Profesional'
        )
        self.assertEqual(preventivo_profesional['pueblos_originarios'], '2')
        self.assertEqual(preventivo_profesional['migrantes'], '1')
        self.assertEqual(len(desglose), 3)
        workbook.close()

    def test_sums_age_bands_split_by_sex(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A02'
        hoja['A6'] = 'REM-A02'
        hoja['A8'] = 'SECCIÓN A: EXÁMENES'
        hoja['A9'] = 'ACTIVIDAD'
        hoja['B9'] = 'TOTAL'
        hoja['D9'] = '0 - 4 años'
        hoja['F9'] = '5 - 9 años'
        hoja['A10'] = 'Examen preventivo'
        hoja['B10'] = 10
        hoja['D10'] = 2
        hoja['E10'] = 3
        hoja['F10'] = 1
        hoja['G10'] = 4

        detalle = parsear_hoja_rem(hoja, rango_etario='0 - 4 años')

        self.assertEqual(detalle['secciones'][0]['tablas'][0]['filas'][0]['total_rango'], '5')
        workbook.close()

    def test_a05_section_k_keeps_each_age_range_in_its_excel_column(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A05'
        hoja['A6'] = 'REM-A05'
        hoja['A151'] = 'SECCIÓN K: INGRESOS AL PROGRAMA DEL ADULTO MAYOR SEGÚN CONDICIÓN'
        hoja['A152'] = 'CONDICIÓN'
        hoja['C152'] = 'TOTAL'
        hoja['F152'] = '65 - 69 años'
        hoja['H152'] = '70 - 74 años'
        hoja['J152'] = '75 - 79 años'
        hoja['L152'] = '80 y más años'
        hoja['A153'] = 'EMPAM'
        hoja['B154'] = 'Autovalente sin Riesgo'
        for column, value in (
            ('C', 7), ('D', 3), ('E', 4),
            ('F', 2), ('G', 3), ('H', 1), ('I', 1),
            ('J', 0), ('K', 0), ('L', 0), ('M', 0),
            ('N', 1), ('O', 0),
        ):
            hoja[f'{column}154'] = value

        detalle = parsear_hoja_rem(hoja)
        tabla = next(
            tabla
            for seccion in detalle['secciones']
            for tabla in seccion['tablas']
            if tabla.get('es_seccion_k05')
        )
        fila = tabla['filas'][0]
        self.assertEqual(
            [(rango['hombres'], rango['mujeres']) for rango in fila['rangos']],
            [('2', '3'), ('1', '1'), ('0', '0'), ('0', '0')],
        )
        self.assertEqual(fila['pueblos_originarios'], '1')
        self.assertEqual(fila['migrantes'], '0')
        workbook.close()

    def test_a05_section_v_keeps_four_parent_conditions_and_excel_totals(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A05'
        hoja['A6'] = 'REM-A05'
        hoja['A367'] = 'SECCIÓN V: INGRESOS Y EGRESOS DEL PROGRAMA'
        hoja['A368'] = 'TIPO DE INGRESO O EGRESO'
        hoja['B368'] = 'TOTAL'
        hoja['A371'] = 'Ingresos persona con dependencia severa'
        hoja['A372'] = 'Ingresos con Plan de Cuidado Integral'
        hoja['B372'] = 0
        hoja['C372'] = 0
        hoja['D372'] = 0
        hoja['A373'] = 'Ingresos con Plan de Cuidado Integral (no ingresados)'
        hoja['B373'] = 7
        hoja['C373'] = 4
        hoja['D373'] = 3
        hoja['G373'] = 1
        hoja['I373'] = 2
        hoja['A374'] = 'Ingreso Cuidador'
        hoja['A376'] = 'Ingreso con Plan de Cuidado al cuidador'
        hoja['B376'] = 7
        hoja['C376'] = 3
        hoja['D376'] = 4
        hoja['A377'] = 'Egresos persona con dependencia'
        hoja['A381'] = 'Egresos por fallecimiento'
        hoja['B381'] = 4
        hoja['C381'] = 1
        hoja['D381'] = 3
        hoja['A383'] = 'Egreso Cuidador'
        hoja['A388'] = 'Egreso por fallecimiento cuidador'
        hoja['B388'] = 4
        hoja['C388'] = 1
        hoja['D388'] = 3

        detalle = parsear_hoja_rem(hoja)
        tabla = next(
            tabla
            for seccion in detalle['secciones']
            for tabla in seccion['tablas']
            if tabla.get('es_seccion_v')
        )

        condiciones = [fila['tipo_control'] for fila in tabla['filas_v']]
        self.assertIn('Ingresos persona con dependencia severa', condiciones)
        self.assertIn('Ingreso Cuidador', condiciones)
        self.assertIn('Egresos persona con dependencia', condiciones)
        self.assertIn('Egreso Cuidador', condiciones)
        ingreso = next(
            fila for fila in tabla['filas_v']
            if fila['nombre'].startswith('Ingresos con Plan de Cuidado Integral (no ingresados)')
        )
        self.assertEqual((ingreso['total'], ingreso['hombres'], ingreso['mujeres']), ('7', '4', '3'))
        workbook.close()

    def test_a05_section_w_separates_intersector_paig_and_intersex_ranges(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A05'
        hoja['A6'] = 'REM-A05'
        hoja['A390'] = 'SECCIÓN W: INGRESO Y EGRESO PROGRAMA ACOMPAÑAMIENTO'
        hoja['A391'] = 'TIPO DE INGRESO O EGRESO'
        hoja['A395'] = 'INGRESOS'
        hoja['B395'] = 5
        hoja['C395'] = 1
        hoja['D395'] = 2
        hoja['E395'] = 2
        hoja['F395'] = 3
        hoja['G395'] = 1
        hoja['H395'] = 1
        hoja['Q395'] = 4
        hoja['R395'] = 6
        hoja['A396'] = 'Ingresos con nivel de riesgo bajo'
        hoja['B396'] = 2

        detalle = parsear_hoja_rem(hoja)
        tabla = next(
            tabla
            for seccion in detalle['secciones']
            for tabla in seccion['tablas']
            if tabla.get('es_seccion_w')
        )

        ingreso = next(fila for fila in tabla['filas_w'] if fila['tipo_control'] == 'INGRESOS')
        self.assertEqual(ingreso['rango_3_9_hombres'], '1')
        self.assertEqual(ingreso['rango_3_9_mujeres'], '2')
        self.assertEqual(ingreso['rango_3_9_intersexual'], '2')
        self.assertEqual(ingreso['rango_10_17_hombres'], '3')
        self.assertEqual(ingreso['rango_10_17_mujeres'], '1')
        self.assertEqual(ingreso['rango_10_17_intersexual'], '1')
        self.assertEqual(ingreso['procedencia']['intersector'], '4')
        self.assertEqual(ingreso['procedencia']['consulta_paig'], '6')
        workbook.close()

    def test_a06_a3_and_b1_keep_their_xlsm_format_and_order(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A06'
        hoja['A6'] = 'REM-A06'
        hoja['A33'] = 'SECCIÓN A.3: CONSULTORÍAS DE SALUD MENTAL OTORGADA POR EL NIVEL DE ESPECIALIDAD'
        hoja['A34'] = 'ACTIVIDAD'
        hoja['B34'] = 'TOTAL CONSULTORÍAS Y TELECONSULTORÍAS OTORGADAS'
        hoja['C34'] = 'CONSULTORÍAS Y TELECONSULTORÍAS OTORGADAS'
        hoja['E34'] = 'TOTAL N.º DE CASOS REVISADOS'
        hoja['H34'] = 'Participantes'
        hoja['A36'] = 'Consultorías de Salud Mental'
        hoja['B36'] = 5
        hoja['C36'] = 3
        hoja['D36'] = 2
        hoja['E36'] = 4
        hoja['F36'] = 2
        hoja['G36'] = 2
        hoja['H36'] = 1
        hoja['I36'] = 1
        hoja['J36'] = 1
        hoja['K36'] = 1
        hoja['L36'] = 0
        hoja['M36'] = 0
        hoja['A39'] = 'SECCIÓN B.1: ACTIVIDADES GRUPALES'
        hoja['A40'] = 'ACTIVIDAD'
        hoja['B40'] = 'PROFESIONAL'
        hoja['C40'] = 'TOTAL'
        hoja['A41'] = 'Psicoterapia Grupal'
        hoja['B41'] = 'Médico/a Psiquiatra'
        hoja['C41'] = 3
        hoja['B42'] = 'Psicólogo/a'
        hoja['C42'] = 2
        hoja['A43'] = 'Psicoterapia Familiar'
        hoja['B43'] = 'Médico/a Psiquiatra'
        hoja['C43'] = 4
        hoja['B44'] = 'Psicólogo/a'
        hoja['C44'] = 1
        hoja['A45'] = 'SECCIÓN B.2: REHABILITACIÓN'

        detalle = parsear_hoja_rem(hoja)
        secciones = detalle['secciones']
        a3 = next(s for s in secciones if s['titulo'].startswith('SECCIÓN A.3'))
        b1 = next(s for s in secciones if s['titulo'].startswith('SECCIÓN B.1'))
        b2 = next(s for s in secciones if s['titulo'].startswith('SECCIÓN B.2'))
        fila_a3 = a3['tablas'][0]['filas_a06_a3'][0]
        filas_b1 = b1['tablas'][0]['filas_a06_b1']

        self.assertEqual(fila_a3['total_otorgadas'], '5')
        self.assertEqual(fila_a3['infanto_adolescente'], '3')
        self.assertEqual(fila_a3['adulto'], '2')
        self.assertEqual(fila_a3['casos_revisados'], '4')
        self.assertEqual(fila_a3['hombres'], '2')
        self.assertEqual(fila_a3['mujeres'], '2')
        self.assertEqual([fila['total'] for fila in filas_b1], ['3', '2', '4', '1'])
        self.assertLess(secciones.index(a3), secciones.index(b1))
        self.assertLess(secciones.index(b1), secciones.index(b2))
        workbook.close()

    def test_a02_sections_c_and_d_show_their_own_sex_totals(self):
        self.user.perfil.rol = 'DIRECTORA'
        self.user.perfil.save()
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A02'
        hoja['A6'] = 'REM-A02'
        sections = (
            ('A', 'EMP REALIZADO POR PROFESIONAL', [('TOTAL', 100, 40, 60), ('Médico', 100, 40, 60)]),
            ('B', 'ESTADO NUTRICIONAL', [('TOTAL', 100, 40, 60), ('Normal', 20, 8, 12)]),
            ('C', 'ESTADO DE SALUD', [('Tabaquismo', 999, 13, 40), ('Presión arterial', 35, 17, 18)]),
            ('D', 'EXÁMENES DE LABORATORIO', [('Glicemia', 84, 32, 52), ('Colesterol', 89, 22, 67)]),
        )
        row = 8
        for code, title, values in sections:
            hoja.cell(row, 1, f'SECCIÓN {code}: {title}')
            hoja.cell(row + 1, 1, 'ESTADO')
            hoja.cell(row + 1, 2, 'TOTAL')
            hoja.cell(row + 1, 5, '15 - 19 años')
            hoja.cell(row + 1, 7, '20 - 24 años')
            for column, label in enumerate(
                ('Ambos Sexos', 'Hombres', 'Mujeres', 'Hombres', 'Mujeres', 'Hombres', 'Mujeres'),
                start=2,
            ):
                hoja.cell(row + 2, column, label)
            for offset, (label, total, hombres, mujeres) in enumerate(values, start=3):
                for column, value in enumerate(
                    (label, total, hombres, mujeres, 0, 0, hombres, mujeres),
                    start=1,
                ):
                    hoja.cell(row + offset, column, value)
            row += 3 + len(values)
        content = BytesIO()
        workbook.save(content)
        workbook.close()
        archive = ArchivoREM.objects.create(
            archivo=SimpleUploadedFile('a02.xlsx', content.getvalue()),
            nombre_original='a02.xlsx', ano=2026, mes=1, serie='REM Serie A',
            subido_por=self.user,
        )
        self.archives.append(archive)

        for params in (
            {},
            {'seccion': 'SECCIÓN C: ESTADO DE SALUD', 'tipo_control': 'Tabaquismo'},
            {'seccion': 'SECCIÓN D: EXÁMENES DE LABORATORIO', 'tipo_control': 'Glicemia'},
        ):
            with self.subTest(params=params):
                response = self.client.get(reverse('rem_analisis'), {
                    'archivo': archive.id, 'hoja': 'A02', **params,
                })
                self.assertEqual(response.status_code, 200)
                sections_by_code = {
                    section['titulo'][8]: section
                    for section in response.context['detalle']['secciones']
                }
                expected_codes = {params['seccion'][8]} if params else {'A', 'B', 'C', 'D'}
                self.assertEqual(set(sections_by_code), expected_codes)
                for code, expected in {
                    'A': {'ambos': '100', 'hombres': '40', 'mujeres': '60'},
                    'B': {'ambos': '100', 'hombres': '40', 'mujeres': '60'},
                    'C': {'ambos': '88', 'hombres': '30', 'mujeres': '58'},
                    'D': {'ambos': '173', 'hombres': '54', 'mujeres': '119'},
                }.items():
                    if code in sections_by_code:
                        self.assertEqual(
                            sections_by_code[code]['tablas'][0]['matriz_a02']['universo'],
                            expected,
                        )
                        self.assertContains(response, f'>{expected["ambos"]}</td>')

    def test_extracts_values_from_a_sheet_without_standard_table_headers(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'REM-A01'
        hoja['A1'] = 'MINISTERIO DE SALUD'
        hoja['C12'] = 'Niños 12-23m DSM normal'
        hoja['D12'] = 371

        detalle = parsear_hoja_rem(hoja)

        self.assertEqual(listar_hojas_rem(workbook)[0]['codigo'], 'A01')
        self.assertEqual(detalle['total_suma'], '371')
        self.assertEqual(
            detalle['secciones'][0]['tablas'][0]['filas'][0]['tipo_control'],
            'Niños 12-23m DSM normal',
        )
        workbook.close()

    def test_analysis_view_filters_rows_by_age_range(self):
        archive = self.crear_archivo(month=1, total=10)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'edad': '5 - 9 años',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'REM-A01. CONTROLES DE SALUD')
        self.assertContains(response, '5 - 9 años')
        self.assertContains(response, '>6<')
        detalle = response.context['detalle']
        tabla = detalle['secciones'][0]['tablas'][0]
        self.assertEqual(
            {fila['rango_etario'] for fila in tabla['filas']},
            {'5 - 9 años'},
        )
        self.assertEqual(len(tabla['desglose_demografico']), 3)
        self.assertEqual(
            {fila['pueblos_originarios'] for fila in tabla['desglose_demografico']},
            {'15', '25', '35'},
        )
        grupos = {grupo['tipo_control']: grupo['filas'] for grupo in tabla['grupos_control']}
        self.assertEqual(set(grupos), {'Control preventivo', 'Control odontológico'})
        self.assertEqual(len(grupos['Control preventivo']), 2)
        self.assertIsNone(grupos['Control preventivo'][0]['masculino_total'])
        self.assertIsNone(grupos['Control preventivo'][0]['femenino_total'])
        totales = {
            grupo['tipo_control']: grupo['total_rango_suma']
            for grupo in tabla['grupos_control']
        }
        self.assertEqual(totales, {'Control preventivo': '11', 'Control odontológico': '3'})
        preventivo = next(
            grupo for grupo in response.context['detalle']['secciones'][0]['tablas'][0]['grupos_control']
            if grupo['tipo_control'] == 'Control preventivo'
        )
        self.assertEqual(
            preventivo['filas_adicionales'][0]['valores_columnas'][:2],
            ['4', '6'],
        )
        self.assertFalse(preventivo['mostrar_columnas_sexo'])
        self.assertEqual(
            [columna['label'] for columna in preventivo['columnas_adicionales'][:2]],
            ['Masculino', 'Femenino'],
        )
        self.assertContains(response, 'Masculino')
        self.assertContains(response, 'Femenino')
        self.assertNotContains(response, 'Total del control por sexo')
        self.assertContains(response, 'Profesional: Profesional')
        self.assertNotContains(response, '<th style="text-align: right;">Total</th>')
        self.assertContains(response, '<th>Total</th>')
        self.assertNotContains(response, 'Suma de la sección')
        self.assertNotContains(response, 'Suma de valores numéricos')
        self.assertNotContains(response, 'El filtro de edad no modifica este desglose.')

    def test_age_options_are_limited_by_section_and_selected_control(self):
        archive = self.crear_archivo(month=1, total=10, include_section_b=True)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': 'SECCIÓN B: CONTROLES DE SALUD SEGÚN CICLO VITAL',
            'tipo_control': 'De salud',
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.context['rangos_disponibles'],
            ['Menos de 1 mes', '1 mes', '2 meses', '80 y más años'],
        )
        self.assertEqual(response.context['tipos_control_disponibles'], ['De salud'])
        grupo = response.context['detalle']['secciones'][0]['tablas'][0]['grupos_control'][0]
        self.assertFalse(grupo['mostrar_columnas_sexo'])
        self.assertEqual(
            [column['label'] for column in grupo['columnas_adicionales']],
            [
                'Masculino',
                'Femenino',
                'Control con presencia del padre (menor a 1 año)',
                'Control con presencia del padre (1 año a 3 años 11 meses 29 días)',
                'SENAME',
                'Mejor Niñez',
                'Pueblos originarios',
                'Migrantes',
            ],
        )
        self.assertEqual(
            grupo['filas_adicionales'][0]['valores_columnas'],
            ['1', '2', '4', '5', '6', '7', '8', '9'],
        )
        self.assertEqual(
            [(fila['rango_etario'], fila['total_rango']) for fila in grupo['filas']],
            [
                ('Menos de 1 mes', '0'),
                ('1 mes', '1'),
                ('2 meses', '1'),
                ('80 y más años', '1'),
            ],
        )
        self.assertEqual(
            response.context['detalle']['secciones'][0]['titulo'],
            'SECCIÓN B: CONTROLES DE SALUD SEGÚN CICLO VITAL',
        )
        self.assertContains(response, '>De salud</option>')
        self.assertNotContains(response, '>Control odontológico</option>')
        rendered = response.content.decode()
        self.assertLess(
            rendered.index('name="tipo_control"'),
            rendered.index('name="edad"'),
        )

    def test_age_options_use_requested_section_boundaries(self):
        from reportes.views import _rangos_seccion_rem

        adolescent_ranges = [
            '10 - 14 años',
            '15 - 19 años',
        ]
        child_ranges = [
            'Menos de 1 mes',
            '2 meses',
            '80 y más años',
        ]
        year_ranges = [
            '0 - 4 años',
            '5 - 9 años',
            '10 - 14 años',
            '15 - 19 años',
            '80 y más años',
        ]
        all_ranges = child_ranges + adolescent_ranges + year_ranges
        self.assertEqual(
            _rangos_seccion_rem(
                'SECCIÓN A: CONTROLES',
                ['Menos de 4 años', '5 - 9 años', '80 y más años'],
                all_ranges,
            ),
            ['Menos de 4 años', '5 - 9 años', '80 y más años'],
        )
        self.assertEqual(
            _rangos_seccion_rem('SECCIÓN B: CONTROLES', child_ranges, all_ranges),
            child_ranges,
        )
        self.assertEqual(
            _rangos_seccion_rem('SECCIÓN C: CONTROLES', year_ranges, all_ranges),
            year_ranges,
        )
        self.assertEqual(
            _rangos_seccion_rem('SECCIÓN D: ADOLESCENTES', [], all_ranges),
            adolescent_ranges,
        )
        self.assertEqual(
            _rangos_seccion_rem(
                'SECCIÓN F: CRÓNICOS',
                ['15 - 19 años', '20 - 24 años', '80 y más años'],
                all_ranges,
            ),
            ['15 - 19 años', '20 - 24 años', '80 y más años'],
        )

    def test_extracts_male_and_female_values_for_each_age_range(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A01'
        hoja['A6'] = 'REM-A01'
        hoja['A8'] = 'SECCIÓN C: CONTROLES SEGÚN PROBLEMA DE SALUD'
        hoja['A9'] = 'TIPO DE CONTROL'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['F9'] = 'RANGO ETARIO Y SEXO'
        hoja['F10'] = '0 - 4 años'
        hoja['H10'] = '5 - 9 años'
        hoja['C11'] = 'Ambos Sexos'
        hoja['D11'] = 'Hombres'
        hoja['E11'] = 'Mujeres'
        for column, label in zip('FGHI', ['Hombres', 'Mujeres', 'Hombres', 'Mujeres']):
            hoja[f'{column}11'] = label
        hoja['A12'] = 'Control cardiovascular'
        hoja['B12'] = 'Médico/a'
        hoja['C12'] = 10
        hoja['D12'] = 4
        hoja['E12'] = 6
        hoja['F12'] = 1
        hoja['G12'] = 2
        hoja['H12'] = 3
        hoja['I12'] = 4

        detalle = parsear_hoja_rem(hoja)

        filas = detalle['secciones'][0]['tablas'][0]['filas']
        self.assertEqual(
            [
                (fila['rango_etario'], fila['total_rango'], fila['masculino_rango'], fila['femenino_rango'])
                for fila in filas
            ],
            [('0 - 4 años', '3', '1', '2'), ('5 - 9 años', '7', '3', '4')],
        )
        self.assertEqual(
            (filas[0]['masculino_total'], filas[0]['femenino_total']),
            (None, None),
        )
        workbook.close()

    def test_section_c_moves_sex_totals_and_selected_fields_to_additional_columns(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A01'
        hoja['A6'] = 'REM-A01'
        hoja['A8'] = 'SECCIÓN C: CONTROLES SEGÚN PROBLEMA DE SALUD'
        hoja['A9'] = 'TIPO DE CONTROL'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['F9'] = 'RANGO ETARIO Y SEXO'
        hoja['AN9'] = 'Pueblos Originarios'
        hoja['AO9'] = 'Migrantes'
        hoja['AP9'] = 'Extensión Horaria (PRAPS)'
        hoja['F10'] = '0 - 4 años'
        hoja['H10'] = '5 - 9 años'
        hoja['C11'] = 'Ambos Sexos'
        hoja['D11'] = 'Hombres'
        hoja['E11'] = 'Mujeres'
        for column, label in zip('FGHI', ['Hombres', 'Mujeres', 'Hombres', 'Mujeres']):
            hoja[f'{column}11'] = label
        hoja['A12'] = 'Control cardiovascular'
        hoja['B12'] = 'Médico/a'
        hoja['C12'] = 10
        hoja['D12'] = 4
        hoja['E12'] = 6
        hoja['F12'] = 1
        hoja['G12'] = 2
        hoja['H12'] = 3
        hoja['I12'] = 4
        hoja['AN12'] = 5
        hoja['AO12'] = 2
        hoja['AP12'] = 7

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]

        self.assertEqual(
            [column['label'] for column in tabla['columnas_adicionales']],
            ['Masculino', 'Femenino', 'Pueblos originarios', 'Migrantes', 'Extensión Horaria (PRAPS)'],
        )
        self.assertEqual(
            tabla['filas_adicionales'][0]['valores_columnas'],
            ['4', '6', '5', '2', '7'],
        )
        self.assertEqual(
            [
                (fila['rango_etario'], fila['total_rango'], fila['masculino_rango'], fila['femenino_rango'])
                for fila in tabla['filas']
            ],
            [('0 - 4 años', '3', '1', '2'), ('5 - 9 años', '7', '3', '4')],
        )
        self.assertIsNone(tabla['filas'][0]['masculino_total'])
        self.assertIsNone(tabla['filas'][0]['femenino_total'])
        workbook.close()

    def test_section_c_additional_columns_are_rendered_in_analysis_view(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_c=True,
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': 'SECCIÓN C: CONTROLES SEGÚN PROBLEMA DE SALUD',
            'tipo_control': 'Control cardiovascular',
        })

        self.assertEqual(response.status_code, 200)
        grupo = response.context['detalle']['secciones'][0]['tablas'][0]['grupos_control'][0]
        self.assertEqual(
            [column['label'] for column in grupo['columnas_adicionales']],
            [
                'Masculino',
                'Femenino',
                'Pueblos originarios',
                'Migrantes',
                'Extensión Horaria (PRAPS)',
            ],
        )
        self.assertEqual(
            grupo['filas_adicionales'][0]['valores_columnas'],
            ['4', '6', '5', '2', '7'],
        )
        self.assertContains(response, 'Desglose complementario por columnas')
        self.assertContains(response, 'Extensión Horaria (PRAPS)')
        self.assertContains(response, 'Control cardiovascular')

    def test_section_d_builds_age_and_demographic_summary_from_total_row(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_d=True,
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': (
                'SECCIÓN D: CONTROL DE SALUD INTEGRAL DE ADOLESCENTES '
                '(incluidos en sección B)'
            ),
        })

        self.assertEqual(response.status_code, 200)
        section = response.context['detalle']['secciones'][0]
        table = section['tablas'][0]
        self.assertEqual(table['titulo'], 'Lugar del control, según edad')
        self.assertEqual(
            [
                (
                    row['rango_etario'],
                    row['total_rango'],
                    row['masculino_rango'],
                    row['femenino_rango'],
                )
                for row in table['filas']
            ],
            [('10 - 14 años', '36', '10', '26'), ('15 - 19 años', '32', '8', '24')],
        )
        self.assertEqual(
            [column['label'] for column in table['columnas_adicionales']],
            ['Pueblos originarios', 'Migrantes', 'SENAME', 'Mejor Niñez'],
        )
        self.assertEqual(
            table['filas_adicionales'][0]['valores_columnas'],
            ['8', '1', '0', '2'],
        )
        self.assertEqual(
            [
                (lugar['nombre'], [fila['total_rango'] for fila in lugar['filas']])
                for lugar in table['lugares_control']
            ],
            [
                ('En Espacio Amigable', ['4', '6']),
                ('En otros espacios del Establecimiento de Salud', ['24', '20']),
                ('En Establecimientos Educacionales', ['8', '6']),
                ('En otros lugares fuera del Establecimiento de Salud', ['0', '0']),
            ],
        )
        for total_fila in table['filas']:
            filas_rango = [
                fila
                for lugar in table['lugares_control']
                for fila in lugar['filas']
                if fila['rango_etario'] == total_fila['rango_etario']
            ]
            self.assertEqual(
                sum(int(fila['total_rango']) for fila in filas_rango),
                int(total_fila['total_rango']),
            )
            self.assertEqual(
                sum(int(fila['masculino_rango']) for fila in filas_rango),
                int(total_fila['masculino_rango']),
            )
            self.assertEqual(
                sum(int(fila['femenino_rango']) for fila in filas_rango),
                int(total_fila['femenino_rango']),
            )
        self.assertEqual(
            response.context['rangos_disponibles'],
            ['10 - 14 años', '15 - 19 años'],
        )
        self.assertContains(response, 'Masculino')
        self.assertContains(response, 'Femenino')
        self.assertContains(response, 'Mejor Niñez')
        grupo = table['grupos_control'][0]
        self.assertFalse(grupo['mostrar_tabla_etaria'])
        self.assertEqual(
            [
                (
                    lugar['nombre'],
                    lugar['total_rango_suma'],
                    lugar['total_masculino_rango'],
                    lugar['total_femenino_rango'],
                )
                for lugar in grupo['lugares_control']
            ],
            [
                ('En Espacio Amigable', '10', '4', '6'),
                ('En otros espacios del Establecimiento de Salud', '44', '11', '33'),
                ('En Establecimientos Educacionales', '14', '3', '11'),
                ('En otros lugares fuera del Establecimiento de Salud', '0', '0', '0'),
            ],
        )
        html = response.content.decode()
        self.assertEqual(html.count('<th>Rango etario</th>'), 4)
        self.assertNotContains(response, '<th>Lugar del control</th>')
        for place_name in (
            'En Espacio Amigable',
            'En otros espacios del Establecimiento de Salud',
            'En Establecimientos Educacionales',
            'En otros lugares fuera del Establecimiento de Salud',
        ):
            self.assertEqual(html.count(place_name), 1)
        self.assertContains(response, '<th>Total</th>')
        self.assertContains(response, '<th style="text-align: right;">44</th>')
        self.assertContains(response, '<th style="text-align: right;">11</th>')
        self.assertContains(response, '<th style="text-align: right;">33</th>')
        self.assertEqual(grupo['total_rango_suma'], '68')
        self.assertEqual(grupo['total_masculino_rango'], '18')
        self.assertEqual(grupo['total_femenino_rango'], '50')

        filtered_response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': (
                'SECCIÓN D: CONTROL DE SALUD INTEGRAL DE ADOLESCENTES '
                '(incluidos en sección B)'
            ),
            'edad': '15 - 19 años',
        })
        filtered_table = filtered_response.context['detalle']['secciones'][0]['tablas'][0]
        self.assertTrue(all(
            fila['rango_etario'] == '15 - 19 años'
            for lugar in filtered_table['lugares_control']
            for fila in lugar['filas']
        ))

    def test_section_e_displays_course_indicators_demographics_and_school_total(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_e=True,
        )
        section_title = (
            'SECCIÓN E: CONTROLES INDIVIDUALES DE SALUD EN '
            'ESTABLECIMIENTOS EDUCACIONALES'
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
        })

        self.assertEqual(response.status_code, 200)
        section = response.context['detalle']['secciones'][0]
        table = section['tablas'][0]
        self.assertTrue(table['es_seccion_e'])
        self.assertEqual(
            [curso['nombre'] for curso in table['cursos']],
            [
                'Kínder',
                'Primero básico',
                'Segundo básico',
                'Tercero básico',
                'Cuarto básico',
            ],
        )
        self.assertEqual(
            [column['label'] for column in table['columnas_curso']],
            [
                'Total casos gestionados',
                'Casos pesquisados con riesgo',
                'Diagnóstico participativo',
                'Número de problemáticas intervenidas',
                'Intervenciones educativas finalizadas',
            ],
        )
        self.assertEqual(
            table['cursos'][0]['valores'],
            ['4', '3', '2', '1', '1'],
        )
        self.assertEqual(
            [column['label'] for column in table['columnas_demograficas']],
            ['Pueblos originarios', 'Migrantes', 'SENAME', 'Mejor Niñez'],
        )
        self.assertEqual(table['valores_demograficos'], ['2', '3', '3', '3'])
        self.assertNotIn('valores_demograficos', table['cursos'][0])
        self.assertEqual(table['total_establecimientos'], '4')
        self.assertEqual(
            response.context['tipos_control_disponibles'],
            [
                'Kínder',
                'Primero básico',
                'Segundo básico',
                'Tercero básico',
                'Cuarto básico',
            ],
        )
        for label in (
            'Total casos gestionados',
            'Casos pesquisados con riesgo',
            'Diagnóstico participativo',
            'Número de problemáticas intervenidas',
            'Intervenciones educativas finalizadas',
            'Pueblos originarios',
            'Migrantes',
            'SENAME',
            'Mejor Niñez',
            'Total de establecimientos educacionales',
        ):
            self.assertContains(response, label)
        self.assertContains(response, '20')
        html = response.content.decode()
        self.assertEqual(html.count('<th>Curso</th>'), 1)
        self.assertLess(
            html.index('Pueblos originarios'),
            html.index('Total casos gestionados'),
        )
        self.assertContains(
            response,
            '<th>Total de establecimientos educacionales</th>\n'
            '                        <td colspan="5" style="text-align: right;">4</td>',
        )

        filtered_response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
            'tipo_control': 'Segundo básico',
        })
        filtered_table = filtered_response.context['detalle']['secciones'][0]['tablas'][0]
        self.assertEqual(
            [curso['nombre'] for curso in filtered_table['cursos']],
            ['Segundo básico'],
        )

    def test_section_f_displays_demographics_per_control_without_professional(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_f=True,
        )
        section_title = (
            'SECCIÓN F: CONTROLES INTEGRALES DE PERSONAS CON CONDICIONES '
            'CRÓNICAS (incluidos en Secciones B y C)'
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
            'edad': '15 - 19 años',
        })

        self.assertEqual(response.status_code, 200)
        table = response.context['detalle']['secciones'][0]['tablas'][0]
        self.assertTrue(table['es_seccion_f'])
        self.assertEqual(
            [column['label'] for column in table['columnas_adicionales']],
            ['Migrantes', 'Pueblos originarios'],
        )
        self.assertEqual(
            [
                (fila['tipo_control'], fila['profesional'], fila['rango_etario'])
                for fila in table['filas']
            ],
            [
                ('Control integral con riesgo leve (G1)', '', '15 - 19 años'),
                ('Control integral con riesgo alto (G3)', '', '15 - 19 años'),
            ],
        )
        grupos = table['grupos_control']
        self.assertEqual(
            [
                (grupo['tipo_control'], grupo['filas_adicionales'][0]['valores_columnas'])
                for grupo in grupos
            ],
            [
                ('Control integral con riesgo leve (G1)', ['2', '3']),
                ('Control integral con riesgo alto (G3)', ['4', '6']),
            ],
        )
        self.assertTrue(all(grupo['sin_profesional'] for grupo in grupos))
        html = response.content.decode()
        self.assertEqual(html.count('Datos únicos del control'), 2)
        self.assertNotContains(response, 'Profesional</th>')
        self.assertNotContains(response, 'Profesional: —')
        for label in ('Migrantes', 'Pueblos originarios', 'Rango etario', 'Total del rango'):
            self.assertContains(response, label)

    def test_section_g_displays_one_pap_results_table_by_age(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_g=True,
        )
        section_title = (
            'SECCIÓN G. PROGRAMA DE CANCER DE CUELLO UTERINO: PAP TOMADOS '
            'E INFORMADOS SEGÚN RESULTADOS Y GRUPOS DE EDAD'
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
        })

        self.assertEqual(response.status_code, 200)
        section = response.context['detalle']['secciones'][0]
        self.assertEqual(len(section['tablas']), 1)
        table = section['tablas'][0]
        self.assertTrue(table['es_seccion_g'])
        self.assertEqual(
            [column['label'] for column in table['columnas_g']],
            [
                'TOTAL',
                'Normales',
                'Inadecuados',
                'Atípicos',
                'Positivo (HPV)',
                'Positivo (NIE I)',
                'Positivo (NIE II)',
                'Positivo (NIE III)',
                'Positivo (Epidermoide)',
                'Positivo (Adenocarcinoma)',
                "Total PAP's informados en trans masculino",
            ],
        )
        self.assertEqual(
            [
                (row['rango_etario'], row['valores'])
                for row in table['filas']
            ],
            [
                ('Menor de 25 años', ['8', '7', '0', '0', '1', '0', '0', '0', '0', '0', '0']),
                ('25 a 29 años', ['13', '11', '1', '1', '0', '0', '0', '1', '0', '0', '2']),
            ],
        )
        self.assertEqual(
            table['totales_g'],
            ['21', '18', '1', '1', '1', '0', '1', '0', '0', '0', '2'],
        )
        html = response.content.decode()
        self.assertEqual(html.count('<th>Rango etario</th>'), 1)
        self.assertNotContains(response, 'Profesional</th>')
        self.assertContains(response, "Total PAP&#x27;s informados en trans masculino")
        self.assertEqual(
            response.context['rangos_disponibles'],
            ['Menor de 25 años', '25 a 29 años'],
        )
        filtered_response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
            'edad': '25 a 29 años',
        })
        filtered_table = filtered_response.context['detalle']['secciones'][0]['tablas'][0]
        self.assertEqual(
            [fila['rango_etario'] for fila in filtered_table['filas']],
            ['25 a 29 años'],
        )
        self.assertEqual(
            filtered_table['totales_g'],
            ['13', '11', '1', '1', '0', '0', '0', '1', '0', '0', '2'],
        )
        for prefix, expected_values in (
            ('G.1', ['3', '3', '0', '0', '1', '0', '0', '0', '0', '0', '2']),
            ('G.2', ['4', '4', '1', '0', '0', '1', '0', '0', '0', '1', '3']),
        ):
            with self.subTest(section=prefix):
                g_section_title = (
                    'SECCIÓN ' + prefix + ' PROGRAMA DE CANCER DE CUELLO UTERINO: '
                    'RESULTADOS DE PAP INFORMADOS SEGÚN GRUPOS DE EDAD'
                )
                g_response = self.client.get(reverse('rem_analisis'), {
                    'archivo': archive.id,
                    'hoja': 'A01',
                    'seccion': g_section_title,
                })
                self.assertEqual(g_response.status_code, 200)
                g_section = g_response.context['detalle']['secciones'][0]
                self.assertEqual(len(g_section['tablas']), 1)
                g_table = g_section['tablas'][0]
                self.assertTrue(g_table['es_seccion_g'])
                self.assertEqual(g_table['filas'][0]['valores'], expected_values)
                self.assertEqual(g_table['totales_g'], expected_values)
                self.assertEqual(
                    g_response.context['rangos_disponibles'],
                    ['Menor de 25 años'],
                )
                filtered_g_response = self.client.get(reverse('rem_analisis'), {
                    'archivo': archive.id,
                    'hoja': 'A01',
                    'seccion': g_section_title,
                    'edad': 'Menor de 25 años',
                })
                filtered_g_table = (
                    filtered_g_response.context['detalle']['secciones'][0]['tablas'][0]
                )
                self.assertEqual(len(filtered_g_table['filas']), 1)
                self.assertEqual(filtered_g_table['totales_g'], expected_values)

    def test_section_h_displays_vph_results_and_filters_by_age(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_h=True,
        )
        section_title = (
            'SECCIÓN H. PROGRAMA DE CANCER DE CUELLO UTERINO: VPH TOMADOS '
            'E INFORMADOS SEGÚN RESULTADOS Y GRUPOS DE EDAD'
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
        })

        self.assertEqual(response.status_code, 200)
        section = next(
            item for item in response.context['detalle']['secciones']
            if item['titulo'] == section_title
        )
        self.assertEqual(len(section['tablas']), 1)
        table = section['tablas'][0]
        self.assertTrue(table['es_seccion_h'])
        self.assertEqual(
            [
                (group['label'], [column['label'] for column in group['columnas']])
                for group in table['grupos_columnas_h']
            ],
            [
                ('Total examen VPH convencional', ['Total examen VPH convencional']),
                ('Resultados de VPH convencional informados', ['VPH (-)', 'VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)']),
                ('VPH informado en trans masculino', ['VPH informado en trans masculino']),
                ('Total Examen Autotoma de VPH', ['Total Examen Autotoma de VPH']),
                ('Resultados de autotoma de VPH informados', ['VPH (-)', 'VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)']),
                ('VPH autotoma en trans masculino informados', ['VPH autotoma en trans masculino informados']),
                ('Total exámenes tamizaje priorizado', ['Total exámenes tamizaje priorizado']),
            ],
        )
        self.assertEqual(
            [column['label'] for column in table['columnas_h_adicionales']],
            [],
        )
        self.assertEqual(
            [row['valores'] for row in table['filas']],
            [
                ['4', '3', '0', '0', '1', '0', '0', '1', '0', '1', '0', '0', '0'],
                ['2', '0', '1', '0', '1', '1', '0', '1', '0', '2', '0', '1', '2'],
            ],
        )
        self.assertEqual(
            table['totales_h'],
            ['6', '3', '1', '0', '2', '3', '0', '1', '1', '0', '0', '1', '2'],
        )
        self.assertEqual(
            response.context['rangos_disponibles'],
            ['30 a 34 años', '35 a 39 años'],
        )
        self.assertContains(response, 'VPH convencional')
        self.assertContains(response, 'VPH (-)')
        self.assertContains(response, 'Total exámenes tamizaje priorizado')

        filtered_response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'seccion': section_title,
            'edad': '35 a 39 años',
        })
        filtered_table = next(
            item for item in filtered_response.context['detalle']['secciones']
            if item['titulo'] == section_title
        )['tablas'][0]
        self.assertEqual(
            [row['rango_etario'] for row in filtered_table['filas']],
            ['35 a 39 años'],
        )
        self.assertEqual(
            filtered_table['totales_h'],
            ['0', '1', '0', '1', '1', '1', '0', '0', '2', '2', '1'],
        )
        self.assertContains(filtered_response, 'Total VPH autotoma en trans masculino')

    def test_sections_h1_and_h2_display_grouped_vph_informed_results(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            include_section_h=True,
        )
        subsections = (
            (
                'H.1',
                'SECCIÓN H.1 PROGRAMA DE CANCER DE CUELLO UTERINO: '
                'VPH INFORMADOS, SEGÚN GRUPOS DE EDAD',
                ['30', '6', '4', '3', '1', '7', '9', '11'],
            ),
            (
                'H.2',
                'SECCIÓN H.2 PROGRAMA DE CANCER DE CUELLO UTERINO: '
                'VPH INFORMADOS SEGÚN GRUPOS DE EDAD',
                ['20', '6', '1', '2', '3', '4', '6', '8'],
            ),
        )
        for subsection, section_title, expected_totals in subsections:
            with self.subTest(section=subsection):
                response = self.client.get(reverse('rem_analisis'), {
                    'archivo': archive.id,
                    'hoja': 'A01',
                    'seccion': section_title,
                })

                self.assertEqual(response.status_code, 200)
                section = next(
                    item for item in response.context['detalle']['secciones']
                    if item['titulo'] == section_title
                )
                self.assertEqual(len(section['tablas']), 1)
                table = section['tablas'][0]
                self.assertTrue(table['es_seccion_h'])
                self.assertEqual(
                    [
                        (group['label'], [column['label'] for column in group['columnas']])
                        for group in table['grupos_columnas_h']
                    ],
                    [
                        ('Total de exámenes procesados', ['Total de exámenes procesados']),
                        ('Resultados de VPH informados', ['VPH (-)', 'VPH 16 (+)', 'VPH 18 (+)', 'VPH AR* (+)']),
                        ('VPH informados en trans masculino', ['VPH informados en trans masculino']),
                        ('Examen VPH autotoma informado', ['Examen VPH autotoma informado']),
                        ('Exámenes tamizaje priorizado', ['Exámenes tamizaje priorizado']),
                    ],
                )
                self.assertEqual(
                    [column['label'] for column in table['columnas_h_adicionales']],
                    [],
                )
                self.assertEqual(
                    table['filas'][0]['valores'],
                    (
                        ['20', '4', '3', '2', '1', '5', '6', '7']
                        if subsection == 'H.1'
                        else ['8', '2', '1', '0', '1', '3', '4', '5']
                    ),
                )
                self.assertEqual(table['totales_h'], expected_totals)
                self.assertEqual(
                    response.context['rangos_disponibles'],
                    ['30 a 34 años', '35 a 39 años'],
                )
                filtered_response = self.client.get(reverse('rem_analisis'), {
                    'archivo': archive.id,
                    'hoja': 'A01',
                    'seccion': section_title,
                    'edad': '35 a 39 años',
                })
                filtered_section = next(
                    item for item in filtered_response.context['detalle']['secciones']
                    if item['titulo'] == section_title
                )
                filtered_table = filtered_section['tablas'][0]
                self.assertEqual(
                    [row['rango_etario'] for row in filtered_table['filas']],
                    ['35 a 39 años'],
                )
                self.assertEqual(
                    filtered_table['totales_h'],
                    (
                        ['2', '1', '1', '0', '10', '2', '3', '4']
                        if subsection == 'H.1'
                        else ['4', '0', '2', '2', '12', '1', '2', '3']
                    ),
                )

    def test_preconcepcional_displays_selected_extra_columns_separately_from_age(self):
        archive = self.crear_archivo(
            month=1,
            total=10,
            control_preconcepcional=True,
        )
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'edad': '5 - 9 años',
            'tipo_control': 'Preconcepcional',
        })

        self.assertEqual(response.status_code, 200)
        preconcepcional = next(
            grupo
            for tabla in response.context['detalle']['secciones'][0]['tablas']
            for grupo in tabla['grupos_control']
            if grupo['tipo_control'] == 'Preconcepcional'
        )
        self.assertEqual(
            [columna['label'] for columna in preconcepcional['columnas_adicionales']],
            [
                'Masculino',
                'Femenino',
                'Control con acompañante',
                'Acompañamiento Parental',
                'Espacios Amigables/Adolescentes',
                'SENAME',
                'Mejor Niñez',
                'Pueblos originarios',
                'Migrantes',
                'Personas con discapacidad',
            ],
        )
        fila_profesional = next(
            fila for fila in preconcepcional['filas_adicionales']
            if fila['profesional'] == 'Profesional'
        )
        fila_matrona = next(
            fila for fila in preconcepcional['filas_adicionales']
            if fila['profesional'] == 'Matrona/ón'
        )
        self.assertEqual(
            fila_profesional['valores_columnas'],
            ['4', '6', '10', '11', '12', '13', '14', '15', '16', '17'],
        )
        self.assertEqual(
            fila_matrona['valores_columnas'],
            ['3', '5', '20', '21', '22', '23', '24', '25', '26', '27'],
        )
        profesionales = {
            profesional['nombre']: profesional
            for profesional in preconcepcional['profesionales']
        }
        self.assertEqual(set(profesionales), {'Profesional', 'Matrona/ón'})
        self.assertTrue(profesionales['Profesional']['filas'])
        self.assertTrue(profesionales['Matrona/ón']['filas'])
        self.assertEqual(
            profesionales['Matrona/ón']['fila_adicional'],
            fila_matrona,
        )
        self.assertContains(response, 'Profesional: Profesional')
        self.assertContains(response, 'Profesional: Matrona/ón')
        self.assertContains(response, 'Desglose complementario por columnas')
        self.assertContains(response, 'Control con acompañante')
        self.assertContains(response, 'Acompañamiento Parental')
        self.assertContains(response, 'Personas con discapacidad')
        self.assertContains(response, 'Pueblos originarios')
        self.assertContains(response, 'Migrantes')
        self.assertContains(response, 'no corresponden a un rango etario')
        self.assertContains(response, 'Desglose complementario por columnas')
        self.assertNotContains(response, 'Totales demográficos por tipo de control y profesional')

    def test_other_section_a_controls_use_their_own_extra_column_values(self):
        archive = self.crear_archivo(month=1, total=10)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'edad': '5 - 9 años',
            'tipo_control': 'Control odontológico',
        })

        self.assertEqual(response.status_code, 200)
        grupo = response.context['detalle']['secciones'][0]['tablas'][0]['grupos_control'][0]
        self.assertEqual(grupo['tipo_control'], 'Control odontológico')
        self.assertEqual(
            [columna['label'] for columna in grupo['columnas_adicionales']],
            [
                'Masculino',
                'Femenino',
                'Control con acompañante',
                'Acompañamiento Parental',
                'Espacios Amigables/Adolescentes',
                'SENAME',
                'Mejor Niñez',
                'Pueblos originarios',
                'Migrantes',
                'Personas con discapacidad',
            ],
        )
        self.assertEqual(
            grupo['filas_adicionales'][0]['valores_columnas'],
            ['2', '3', '30', '31', '32', '33', '34', '35', '36', '37'],
        )
        self.assertEqual(
            {fila['rango_etario'] for fila in grupo['filas']},
            {'5 - 9 años'},
        )

    def test_section_b_additional_columns_are_read_from_their_headers(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A01'
        hoja['A8'] = 'SECCIÓN B: CONTROLES DE SALUD SEGÚN CICLO VITAL'
        hoja['A9'] = 'TIPO DE CONTROL'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['D9'] = 'RANGO ETARIO'
        hoja['W9'] = 'Control con pareja, familiar u otro'
        hoja['X9'] = 'Control de diada con presencia del padre'
        hoja['Y9'] = 'Espacios Amigables/ Adolescentes'
        hoja['Z9'] = 'SENAME/ Servicio Nacional de Reinserción social Juvenil'
        hoja['AA9'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
        hoja['AB9'] = 'Pueblos Originarios'
        hoja['AC9'] = 'Migrantes'
        hoja['AD9'] = 'Personas con discapacidad'
        hoja['D10'] = '0 - 4 años'
        hoja['A11'] = 'Control de ciclo vital'
        hoja['B11'] = 'Médico/a'
        hoja['C11'] = 1
        hoja['D11'] = 1
        hoja['W11'] = 99

        detalle = parsear_hoja_rem(hoja)

        tabla = detalle['secciones'][0]['tablas'][0]
        self.assertEqual(
            [column['label'] for column in tabla['columnas_adicionales']],
            ['SENAME', 'Mejor Niñez', 'Pueblos originarios', 'Migrantes'],
        )
        self.assertEqual(
            tabla['filas_adicionales'][0]['valores_columnas'],
            ['—', '—', '—', '—'],
        )
        workbook.close()

    def test_rem_a04_section_b_initializes_section_code(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A04'
        hoja['A6'] = 'REM-A04'
        hoja['A8'] = 'SECCIÓN B: Consultas de profesionales'
        hoja['A9'] = 'Tipo de control'
        hoja['C9'] = 'TOTAL'
        hoja['F10'] = '0 - 4 años'
        hoja['G10'] = '5 - 9 años'
        hoja['C11'] = 'Ambos'
        hoja['D11'] = 'Hombres'
        hoja['E11'] = 'Mujeres'
        hoja['A13'] = 'Control de salud'
        hoja['B13'] = 'Médico/a'
        hoja['C13'] = 3
        hoja['D13'] = 1
        hoja['E13'] = 2
        hoja['F13'] = 1
        hoja['G13'] = 2

        detalle = parsear_hoja_rem(hoja)

        seccion_b = next(
            seccion for seccion in detalle['secciones']
            if seccion['titulo'].startswith('SECCION B')
        )
        self.assertEqual(
            seccion_b['tablas'][0]['titulo'],
            'Consultas de profesionales no médicos',
        )
        workbook.close()

    def test_rem_a04_unique_columns_are_available_for_the_summary_table(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A04'
        hoja['A6'] = 'REM-A04'
        hoja['A8'] = 'SECCIÓN A: Consultas Médicas'
        hoja['A9'] = 'Tipo de control'
        hoja['B9'] = 'Profesional'
        hoja['C9'] = 'TOTAL'
        hoja['D9'] = 'RANGO ETARIO'
        hoja['D10'] = '0 - 4 años'
        hoja['E10'] = '5 - 9 años'
        hoja['D11'] = 'Hombres'
        hoja['E11'] = 'Mujeres'
        hoja['G9'] = 'Por Campaña de Invierno'
        hoja['H9'] = 'SENAME'
        hoja['I9'] = 'Servicio Nacional Protección Especializada a la Niñez y Adolescencia'
        hoja['J9'] = 'Pueblos Originarios'
        hoja['K9'] = 'Migrantes'
        hoja['A12'] = 'Consulta médica'
        hoja['B12'] = 'Médico/a'
        hoja['C12'] = 10
        hoja['D12'] = 4
        hoja['E12'] = 6
        hoja['G12'] = 3
        hoja['H12'] = 2
        hoja['I12'] = 1
        hoja['J12'] = 5
        hoja['K12'] = 4
        hoja['A13'] = 'TOTAL'
        hoja['C13'] = 1766
        hoja['D13'] = 655
        hoja['E13'] = 1111
        hoja['G13'] = 30
        hoja['H13'] = 20
        hoja['I13'] = 10
        hoja['J13'] = 50
        hoja['K13'] = 40

        detalle = parsear_hoja_rem(hoja)

        tabla = detalle['secciones'][0]['tablas'][0]
        self.assertEqual(
            [columna['label'] for columna in tabla['columnas_adicionales']],
            [
                'Campaña de Invierno',
                'SENAME',
                'Servicio Nacional Protección Especializada',
                'Pueblos originarios',
                'Migrantes',
            ],
        )
        self.assertEqual(
            tabla['filas_adicionales'][0]['valores_columnas'],
            ['3', '2', '1', '5', '4'],
        )
        from reportes.views import _universo_a04

        universo = _universo_a04(tabla, detalle['secciones'][0]['titulo'])
        self.assertEqual(
            (universo['ambos'], universo['hombres'], universo['mujeres']),
            ('1766', '655', '1111'),
        )
        self.assertEqual(
            (
                universo['campana_invierno'],
                universo['mejor_ninez'],
                universo['sename'],
                universo['migrantes'],
                universo['pueblos_originarios'],
            ),
            ('30', '10', '20', '40', '50'),
        )
        workbook.close()

    def test_singular_month_age_band_is_parsed_as_its_own_group(self):
        workbook = Workbook()
        hoja = workbook.active
        hoja.title = 'A01'
        hoja['A8'] = 'SECCIÓN B: CONTROLES DE SALUD SEGÚN CICLO VITAL'
        hoja['A9'] = 'TIPO DE CONTROL'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['F9'] = 'RANGO ETARIO'
        hoja['F10'] = 'Menos de 1 mes'
        hoja['G10'] = '1 mes'
        hoja['H10'] = '2 meses'
        hoja['A11'] = 'De salud'
        hoja['B11'] = 'Médico/a'
        hoja['C11'] = 6
        hoja['F11'] = 1
        hoja['G11'] = 2
        hoja['H11'] = 3

        detalle = parsear_hoja_rem(hoja)
        filas = detalle['secciones'][0]['tablas'][0]['filas']

        self.assertEqual(
            [(fila['rango_etario'], fila['total_rango']) for fila in filas],
            [('Menos de 1 mes', '1'), ('1 mes', '2'), ('2 meses', '3')],
        )
        workbook.close()

    def test_analysis_view_filters_by_control_type(self):
        archive = self.crear_archivo(month=1, total=10)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'tipo_control': 'Control odontológico',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Control odontológico')
        filas = [
            fila
            for seccion in response.context['detalle']['secciones']
            for tabla in seccion['tablas']
            for fila in tabla['filas']
        ]
        self.assertEqual({fila['tipo_control'] for fila in filas}, {'Control odontológico'})
        self.assertContains(response, 'Control odontológico')
        grupo = response.context['detalle']['secciones'][0]['tablas'][0]['grupos_control'][0]
        self.assertEqual(grupo['total_rango_suma'], '5')

    def test_control_type_keeps_all_professionals_when_excel_group_label_is_blank(self):
        archive = self.crear_archivo(month=1, total=10)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archive.id,
            'hoja': 'A01',
            'tipo_control': 'Control preventivo',
        })

        self.assertEqual(response.status_code, 200)
        filas = [
            fila
            for seccion in response.context['detalle']['secciones']
            for tabla in seccion['tablas']
            for fila in tabla['filas']
        ]
        self.assertEqual({fila['tipo_control'] for fila in filas}, {'Control preventivo'})
        self.assertEqual(
            {fila['profesional'] for fila in filas},
            {'Profesional', 'Matrona/ón'},
        )
        desglose = [
            fila
            for seccion in response.context['detalle']['secciones']
            for tabla in seccion['tablas']
            for fila in tabla['desglose_demografico']
        ]
        self.assertEqual({fila['tipo_control'] for fila in desglose}, {'Control preventivo'})

    def test_progression_view_uses_uploaded_totals_for_each_month(self):
        self.crear_archivo(month=1, total=10)
        self.crear_archivo(month=2, total=20, sheet_name='REM-A01')

        response = self.client.get(reverse('rem_progresion'), {'ano': 2026, 'hoja': 'A01'})

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Progresión mensual')
        self.assertContains(response, 'Enero')
        self.assertContains(response, 'Febrero')
        self.assertContains(response, '20')


class CargaSinMapeosTests(TestCase):
    def test_archivo_valido_sin_mapeos_queda_procesado(self):
        from .services import procesar_archivo_rem

        usuario = User.objects.create_user('cargador', password='x')
        libro = Workbook()
        libro.active.title = 'A01'
        contenido = BytesIO()
        libro.save(contenido)
        archivo = ArchivoREM.objects.create(
            ano=2026, mes=6, nombre_original='junio.xlsx', subido_por=usuario,
            archivo=SimpleUploadedFile('junio.xlsx', contenido.getvalue()),
        )

        ok, _ = procesar_archivo_rem(archivo.id)
        archivo.refresh_from_db()

        self.assertTrue(ok)
        self.assertTrue(archivo.procesado)
        self.assertEqual(archivo.total_indicadores_calculados, 0)


class HistorialCargasGestionTests(TestCase):
    def setUp(self):
        self.gestor = User.objects.create_user('gestor_rem', password='pass123')
        PerfilUsuario.objects.filter(user=self.gestor).update(rol='GESTOR_INFORMACION')
        self.sin_permiso = User.objects.create_user('jefe_rem', password='pass123')
        PerfilUsuario.objects.filter(user=self.sin_permiso).update(rol='JEFE_PROGRAMA')

        self.archivo = ArchivoREM.objects.create(
            ano=2026,
            mes=6,
            nombre_original='junio.xlsx',
            subido_por=self.gestor,
            archivo=SimpleUploadedFile('junio.xlsx', crear_planilla_rem(total=12)),
        )

        programa = ProgramaSalud.objects.create(codigo='REM', nombre='REM')
        meta = MetaSanitaria.objects.create(
            codigo='REM-A01',
            nombre='REM-A01',
            programa=programa,
            meta_esperada=Decimal('80'),
        )
        indicador = IndicadorMeta.objects.create(
            meta=meta,
            codigo='IND-REM-A01',
            nombre='Indicador REM A01',
            tipo_formula='DIRECTO',
        )
        RegistroMedicionREM.objects.create(
            archivo_rem=self.archivo,
            indicador=indicador,
            ano=2026,
            mes=6,
            valor_numerador=Decimal('12'),
            resultado_calculado=Decimal('12'),
            meta_esperada=Decimal('80'),
            porcentaje_cumplimiento=Decimal('15'),
            cumplida=False,
            en_riesgo=False,
        )

    def test_gestor_puede_eliminar_planilla_y_mediciones(self):
        self.client.force_login(self.gestor)

        response = self.client.post(reverse('rem_eliminar', args=[self.archivo.id]))

        self.assertRedirects(response, reverse('rem_historial'))
        self.assertFalse(ArchivoREM.objects.filter(id=self.archivo.id).exists())
        self.assertEqual(RegistroMedicionREM.objects.count(), 0)

    def test_usuario_sin_permiso_no_puede_eliminar(self):
        self.client.force_login(self.sin_permiso)

        response = self.client.post(reverse('rem_eliminar', args=[self.archivo.id]))

        self.assertRedirects(response, reverse('dashboard'))
        self.assertTrue(ArchivoREM.objects.filter(id=self.archivo.id).exists())
