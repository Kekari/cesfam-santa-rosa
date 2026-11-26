from django.test import TestCase, Client
from django.contrib.auth.models import User
from django.urls import reverse
from decimal import Decimal
from io import BytesIO
from unittest.mock import patch
import csv
import openpyxl
from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM
from rem_loader.models import (
    ArchivoREM,
    RegistroMedicionREM,
    MetaMensualProgresionREM,
)
from rem_loader.services import procesar_archivo_rem
from rem_loader.analysis import parsear_hoja_rem
from reportes.views import (
    _completar_totales_sexo_a06, _matriz_rem_a06, _matriz_rem_a07,
    _matriz_etaria_horizontal, _matriz_tabular_rem,
    _matriz_rem_a11, _matriz_a02, _universo_a01,
    _matriz_rem_a01_seccion_a, _matriz_rem_a01_seccion_b,
    _matriz_rem_a01_seccion_c, _matriz_rem_a01_seccion_d,
    _matriz_rem_a01_seccion_f,
)

class SistemaCesfamTests(TestCase):
    def setUp(self):
        self.client = Client()
        # Usuario Admin
        self.admin = User.objects.create_superuser(username='admin_test', password='password123')
        # Usuario Directora
        self.directora = User.objects.create_user(username='directora_test', password='password123')
        self.directora.perfil.rol = 'DIRECTORA'
        self.directora.perfil.save()
        # Usuario Jefe Programa
        self.jefe = User.objects.create_user(username='jefe_test', password='password123')
        self.jefe.perfil.rol = 'JEFE_PROGRAMA'
        self.jefe.perfil.save()

    def test_login_and_dashboard_access(self):
        """Verifica inicio de sesión y acceso al dashboard."""
        login_ok = self.client.login(username='admin_test', password='password123')
        self.assertTrue(login_ok)
        response = self.client.get(reverse('dashboard'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "CESFAM Santa Rosa")

    def test_exportar_excel_response(self):
        """Verifica que el endpoint de exportación Excel devuelva archivo .xlsx."""
        self.client.login(username='admin_test', password='password123')
        response = self.client.get(reverse('exportar_excel') + '?ano=2026&mes=3')
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response['Content-Type'], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

    def test_exportar_csv_response(self):
        """Verifica que el endpoint de exportación CSV devuelva archivo .csv UTF-8."""
        self.client.login(username='directora_test', password='password123')
        response = self.client.get(reverse('exportar_csv') + '?ano=2026&mes=3')
        self.assertEqual(response.status_code, 200)
        self.assertIn('text/csv', response['Content-Type'])

    def test_directora_restricted_from_rem_upload(self):
        """Verifica que la Directora no pueda acceder al formulario de carga REM."""
        self.client.login(username='directora_test', password='password123')
        response = self.client.get(reverse('rem_subir'))
        # Debe redirigir al dashboard por restricción de rol
        self.assertEqual(response.status_code, 302)

    @patch('reportes.views.listar_hojas_archivo')
    def test_jefe_solo_ve_la_hoja_de_su_programa(self, listar_hojas_mock):
        listar_hojas_mock.return_value = [
            {'codigo': 'A01', 'titulo': 'REM-A01 Controles'},
            {'codigo': 'A06', 'titulo': 'REM-06 Salud mental'},
        ]
        self.jefe.perfil.programa_asignado = ProgramaSalud.objects.create(
            codigo='REM-A06',
            nombre='Salud Mental',
        )
        self.jefe.perfil.save()
        ArchivoREM.objects.create(
            archivo='rem_uploads/test-jefe.xlsx',
            nombre_original='REM jefe.xlsx',
            ano=2026,
            mes=3,
        )

        self.client.login(username='jefe_test', password='password123')
        with patch('django.core.files.storage.FileSystemStorage.exists', return_value=True), \
                patch('reportes.views.analizar_archivo', return_value={'secciones': [], 'rangos_etarios': []}):
            response = self.client.get(reverse('dashboard'), {'ano': 2026, 'mes': 3})
            self.assertEqual(response.status_code, 200)
            self.assertEqual([h['codigo'] for h in response.context['hojas']], ['A06'])
            self.assertEqual(response.context['hoja_seleccionada'], 'A06')

            prohibida = self.client.get(reverse('dashboard'), {'ano': 2026, 'mes': 3, 'hoja': 'A01'})
            self.assertEqual(prohibida.status_code, 404)


class TablaREMUniformeTests(TestCase):
    def test_matriz_a03_h_anida_resultados_de_evaluacion(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'N° de escala de depresión GDS-15',
                    'actividad': 'N° de escala de depresión GDS-15',
                    'resultado': '',
                    'total': '25',
                    'rango_etario': '45 - 59 años',
                    'masculino_rango': '10',
                    'femenino_rango': '15',
                },
                {
                    'tipo_control': 'Resultados de evaluación: Bajo riesgo',
                    'actividad': 'Resultados de evaluación',
                    'resultado': 'Bajo riesgo',
                    'total': '25',
                    'rango_etario': '45 - 59 años',
                    'masculino_rango': '10',
                    'femenino_rango': '15',
                },
                {
                    'tipo_control': 'Resultados de evaluación: Riesgo medio',
                    'actividad': 'Resultados de evaluación',
                    'resultado': 'Riesgo medio',
                    'total': '0',
                    'rango_etario': '45 - 59 años',
                    'masculino_rango': '0',
                    'femenino_rango': '0',
                },
            ],
        }

        matriz = _matriz_a02(tabla, None)

        self.assertEqual(matriz['filas'][-2]['actividad'], 'Resultados de evaluación')
        self.assertEqual(matriz['filas'][-2]['resultado'], 'Bajo riesgo')
        self.assertTrue(matriz['filas'][-2]['mostrar_actividad'])
        self.assertEqual(matriz['filas'][-2]['actividad_rowspan'], 2)
        self.assertFalse(matriz['filas'][-1]['mostrar_actividad'])

    def test_matriz_a03_incluye_pueblos_y_migrantes_en_filas_principales(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'Aplicación test de Desarrollo Psicomotor',
                    'actividad': 'Aplicación test de Desarrollo Psicomotor',
                    'resultado': '',
                    'total': '49',
                    'rango_etario': 'Menos de 7 meses',
                    'masculino_rango': '0',
                    'femenino_rango': '0',
                    'pueblos_originarios': '0',
                    'migrantes': '8',
                    'tiene_origen': True,
                },
            ],
        }

        matriz = _matriz_a02(tabla, None)

        self.assertTrue(matriz['con_demograficos'])
        self.assertIsNone(matriz['universo'])
        self.assertEqual(matriz['filas'][0]['pueblos_originarios'], '0')
        self.assertEqual(matriz['filas'][0]['migrantes'], '8')

    def test_matriz_a03_a1_anida_resultados_normal_y_alterado(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'Aplicación Pauta Breve',
                    'actividad': 'Aplicación Pauta Breve',
                    'resultado': '',
                    'total': '27',
                    'rango_etario': 'Menos de 1 mes',
                    'masculino_rango': '0',
                    'femenino_rango': '0',
                },
                {
                    'tipo_control': 'Resultados: Normal',
                    'actividad': 'Resultados',
                    'resultado': 'Normal',
                    'total': '21',
                    'rango_etario': 'Menos de 1 mes',
                    'masculino_rango': '10',
                    'femenino_rango': '11',
                },
                {
                    'tipo_control': 'Resultados: Alterado',
                    'actividad': 'Resultados',
                    'resultado': 'Alterado',
                    'total': '6',
                    'rango_etario': 'Menos de 1 mes',
                    'masculino_rango': '3',
                    'femenino_rango': '3',
                },
            ],
        }

        matriz = _matriz_a02(tabla, None)

        self.assertEqual(matriz['filas'][1]['actividad'], 'Resultados')
        self.assertEqual(matriz['filas'][1]['resultado'], 'Normal')
        self.assertTrue(matriz['filas'][1]['mostrar_actividad'])
        self.assertEqual(matriz['filas'][1]['actividad_rowspan'], 2)
        self.assertFalse(matriz['filas'][2]['mostrar_actividad'])

    def test_matriz_a01_seccion_f_separa_total_sexo_y_edades(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'Control integral con riesgo leve (G1)',
                    'total': '5',
                    'masculino_total': '1',
                    'femenino_total': '4',
                    'rango_etario': '15 - 19 años',
                    'masculino_rango': '0',
                    'femenino_rango': '1',
                },
                {
                    'tipo_control': 'Control integral con riesgo leve (G1)',
                    'total': '5',
                    'masculino_total': '1',
                    'femenino_total': '4',
                    'rango_etario': '20 - 24 años',
                    'masculino_rango': '0',
                    'femenino_rango': '1',
                },
            ],
            'filas_adicionales': [
                {
                    'tipo_control': 'Control integral con riesgo leve (G1)',
                    'pueblos_originarios': '0',
                    'migrantes': '0',
                },
            ],
        }

        matriz = _matriz_rem_a01_seccion_f(tabla)

        self.assertEqual(matriz['filas'][0]['total'], '5')
        self.assertEqual(matriz['filas'][0]['hombres'], '1')
        self.assertEqual(matriz['filas'][0]['mujeres'], '4')
        self.assertEqual(matriz['filas'][0]['valores_rangos'][0], ('0', '1'))
        self.assertEqual(matriz['filas'][0]['migrantes'], '0')

    def test_matriz_a01_seccion_d_muestra_lugar_control_rangos_y_totales(self):
        tabla = {
            'lugares_control': [
                {
                    'nombre': 'En otros espacios del Establecimiento de Salud',
                    'filas': [
                        {
                            'rango_etario': '10 - 14 años',
                            'total_rango': '23',
                            'masculino_rango': '11',
                            'femenino_rango': '12',
                        },
                        {
                            'rango_etario': '15 - 19 años',
                            'total_rango': '9',
                            'masculino_rango': '1',
                            'femenino_rango': '8',
                        },
                    ],
                    'adicionales': {
                        'pueblos_originarios': '5',
                        'migrantes': '3',
                        'sename': '0',
                        'mejor_ninez': '0',
                    },
                },
            ],
            'total_control': {
                'nombre': 'TOTAL',
                'rangos': {
                    '10 - 14 años': {'ambos': '41', 'masculino': '21', 'femenino': '20'},
                    '15 - 19 años': {'ambos': '10', 'masculino': '1', 'femenino': '9'},
                },
                'adicionales': {
                    'pueblos_originarios': '10',
                    'migrantes': '3',
                    'sename': '0',
                    'mejor_ninez': '0',
                },
            },
            'columnas_adicionales': [
                {'key': 'pueblos_originarios', 'label': 'Pueblos originarios'},
                {'key': 'migrantes', 'label': 'Migrantes'},
                {'key': 'sename', 'label': 'SENAME'},
                {'key': 'mejor_ninez', 'label': 'Mejor Niñez'},
            ],
        }

        matriz = _matriz_rem_a01_seccion_d(tabla)

        self.assertEqual(matriz['filas'][0]['lugar'], 'En otros espacios del Establecimiento de Salud')
        self.assertEqual(matriz['filas'][0]['valores_rangos'][0], ('23', '11', '12'))
        self.assertEqual(matriz['filas'][0]['adicionales']['pueblos_originarios'], '5')
        self.assertEqual(matriz['filas'][1]['lugar'], 'TOTAL')
        self.assertEqual(matriz['filas'][1]['valores_rangos'][1], ('10', '1', '9'))

    def test_matriz_a01_seccion_c_anida_profesionales_y_separa_rangos_por_sexo(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'De Salud Cardiovascular',
                    'profesional': 'Médico/a',
                    'total': '615',
                    'rango_etario': '20 - 24 años',
                    'masculino_rango': '1',
                    'femenino_rango': '2',
                },
                {
                    'tipo_control': 'De Salud Cardiovascular',
                    'profesional': 'Enfermera/o',
                    'total': '356',
                    'rango_etario': '20 - 24 años',
                    'masculino_rango': '2',
                    'femenino_rango': '0',
                },
            ],
            'filas_adicionales': [
                {
                    'tipo_control': 'De Salud Cardiovascular',
                    'profesional': 'Médico/a',
                    'masculino_total': '212',
                    'femenino_total': '403',
                    'pueblos_originarios': '62',
                    'migrantes': '13',
                    'extension_horaria_praps': '—',
                },
            ],
        }

        matriz = _matriz_rem_a01_seccion_c(tabla)

        self.assertEqual(matriz['filas'][0]['hombres'], '212')
        self.assertEqual(matriz['filas'][0]['mujeres'], '403')
        self.assertEqual(matriz['filas'][0]['valores_rangos'][0], ('1', '2'))
        self.assertEqual(matriz['filas'][0]['adicionales']['pueblos_originarios'], '62')
        self.assertTrue(matriz['filas'][0]['mostrar_tipo_control'])
        self.assertEqual(matriz['filas'][0]['tipo_control_rowspan'], 2)
        self.assertFalse(matriz['filas'][1]['mostrar_tipo_control'])
        self.assertTrue(matriz['rangos_info'][0]['doble'])

    def test_matriz_a01_seccion_b_anida_profesionales_y_conserva_columnas_reales(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'De salud',
                    'profesional': 'Médico/a',
                    'total': '47',
                    'rango_etario': '1 mes',
                    'total_rango': '27',
                },
                {
                    'tipo_control': 'De salud',
                    'profesional': 'Enfermera/o',
                    'total': '254',
                    'rango_etario': '1 mes',
                    'total_rango': '20',
                },
            ],
            'filas_adicionales': [
                {
                    'tipo_control': 'De salud',
                    'profesional': 'Médico/a',
                    'masculino_total': '24',
                    'femenino_total': '23',
                    'control_padre_34': '20',
                    'control_padre_35': '0',
                    'sename': '0',
                    'mejor_ninez': '0',
                    'pueblos_originarios': '3',
                    'migrantes': '0',
                },
            ],
        }

        matriz = _matriz_rem_a01_seccion_b(tabla)

        self.assertEqual(matriz['filas'][0]['hombres'], '24')
        self.assertEqual(matriz['filas'][0]['mujeres'], '23')
        self.assertEqual(matriz['filas'][0]['adicionales']['pueblos_originarios'], '3')
        self.assertTrue(matriz['filas'][0]['mostrar_tipo_control'])
        self.assertEqual(matriz['filas'][0]['tipo_control_rowspan'], 2)
        self.assertFalse(matriz['filas'][1]['mostrar_tipo_control'])

    def test_matriz_a01_seccion_a_tiene_profesional_y_totales_simples(self):
        tabla = {
            'titulo': 'Controles',
            'filas': [
                {
                    'tipo_control': 'Preconcepcional',
                    'profesional': 'Médico/a',
                    'total': '5',
                    'rango_etario': '15 - 19 años',
                    'total_rango': '2',
                },
                {
                    'tipo_control': 'Preconcepcional',
                    'profesional': 'Matrona/ón',
                    'total': '7',
                    'rango_etario': '15 - 19 años',
                    'total_rango': '4',
                },
            ],
        }

        matriz = _matriz_rem_a01_seccion_a(tabla)

        self.assertEqual(
            [fila['profesional'] for fila in matriz['filas']],
            ['Médico/a', 'Matrona/ón'],
        )
        self.assertTrue(matriz['sin_sexo'])
        self.assertTrue(matriz['total_en_tabla'])
        self.assertFalse(matriz['sin_total'])
        self.assertFalse(matriz['rangos_info'][0]['doble'])
        self.assertTrue(matriz['filas'][0]['mostrar_tipo_control'])
        self.assertEqual(matriz['filas'][0]['tipo_control_rowspan'], 2)
        self.assertFalse(matriz['filas'][1]['mostrar_tipo_control'])

    def test_matriz_a01_usa_formato_a02_y_separa_totales_por_seccion(self):
        tabla = {
            'titulo': 'Controles',
            'filas': [
                {
                    'tipo_control': 'Preconcepcional',
                    'rango_etario': '15 - 19 años',
                    'total': '5',
                    'masculino_total': '2',
                    'femenino_total': '3',
                    'masculino_rango': '1',
                    'femenino_rango': '2',
                },
                {
                    'tipo_control': 'Preconcepcional',
                    'rango_etario': '20 - 24 años',
                    'total': '7',
                    'masculino_total': '3',
                    'femenino_total': '4',
                    'masculino_rango': '3',
                    'femenino_rango': '4',
                },
            ],
        }

        matriz = _matriz_a02(tabla, _universo_a01(tabla))

        self.assertTrue(matriz['total_en_tabla'])
        self.assertFalse(matriz['sin_total'])
        self.assertEqual(matriz['filas'][0]['nombre'], 'Preconcepcional')
        self.assertEqual(matriz['filas'][0]['hombres'], '2')
        self.assertEqual(matriz['filas'][0]['mujeres'], '3')
        self.assertEqual(matriz['universo']['ambos'], '12')

    def test_parsea_a19b_como_tabla_con_encabezados_agrupados(self):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A19b'
        hoja['A6'] = 'REM-A19b Participación social'
        hoja['A8'] = 'SECCIÓN A: ATENCIÓN OFICINAS DE INFORMACIONES'
        hoja['A9'] = 'TIPO DE ATENCION'
        hoja['B9'] = 'N° DE ATENCIONES EN EL MES'
        hoja['E9'] = 'Respuestas del Mes Dentro de Plazos Legales'
        hoja['A10'] = 'TOTAL AMBOS SEXOS'
        hoja['B10'] = 'Hombres'
        hoja['C10'] = 'Mujeres'
        hoja['D10'] = 'Reclamos generados en el mes'
        hoja['E10'] = 'Reclamos generados el mes anterior'
        hoja['A11'] = 'TOTAL DE RECLAMOS'
        hoja['B11'] = 5
        hoja['C11'] = 3
        hoja['D11'] = 2
        hoja['E11'] = 1
        hoja['A12'] = 'Trato no amable'
        hoja['B12'] = 4
        hoja['C12'] = 2
        hoja['D12'] = 2
        hoja['E12'] = 1

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]

        self.assertTrue(tabla['es_rem_tabular'])
        self.assertEqual([fila['tipo_control'] for fila in tabla['filas']], [
            'TOTAL DE RECLAMOS', 'Trato no amable',
        ])
        self.assertEqual(
            [columna['grupo'] for columna in tabla['columnas_adicionales']],
            ['N° DE ATENCIONES EN EL MES'] * 3
            + ['Respuestas del Mes Dentro de Plazos Legales'],
        )
        self.assertEqual(tabla['filas_adicionales'][1]['valores_columnas'], [
            '4', '2', '2', '1',
        ])

    def test_a19a_conserva_columnas_complementarias_de_la_matriz_etaria(self):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A19a'
        hoja['A6'] = 'REM-A19a Promoción y prevención'
        hoja['A8'] = 'SECCIÓN A.1: CONSEJERÍAS INDIVIDUALES'
        hoja['A9'] = 'ÁREAS TEMÁTICAS'
        hoja['B9'] = 'PROFESIONAL'
        hoja['C9'] = 'TOTAL'
        hoja['F9'] = 'RANGO ETARIO Y SEXO'
        hoja['J9'] = 'Migrantes'
        hoja['F10'] = '0 - 4 años'
        hoja['H10'] = '5 - 9 años'
        hoja['F11'] = 'Hombres'
        hoja['G11'] = 'Mujeres'
        hoja['H11'] = 'Hombres'
        hoja['I11'] = 'Mujeres'
        hoja['A12'] = 'Actividad física'
        hoja['B12'] = 'Médico/a'
        hoja['C12'] = 3
        hoja['F12'] = 1
        hoja['G12'] = 2
        hoja['H12'] = 1
        hoja['I12'] = 1
        hoja['J12'] = 2

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]

        self.assertEqual([c['grupo'] for c in tabla['columnas_adicionales']], ['Migrantes'])
        self.assertEqual(tabla['filas_adicionales'][0]['valores_columnas'], ['2'])

    def test_adapta_a11_conservando_procesados_y_reactivos(self):
        tabla = {
            'filas': [{
                'tipo_control': 'Gestantes primer trimestre', 'profesional': '',
                'total': '8', 'procesados_total': '8', 'reactivos_total': '2',
                'rango_etario': '20 - 24 años', 'total_rango': '5',
                'procesados_rango': '5', 'reactivos_rango': '2',
                'tiene_desglose_sexo_etario': False,
            }],
        }

        matriz = _matriz_rem_a11(tabla)

        self.assertEqual(matriz['totales'], ('8', '2'))
        self.assertEqual(matriz['filas'][0]['valores_rangos'], [('5', '2')])
        self.assertEqual(matriz['rangos_info'], [{'nombre': '20 - 24 años'}])

    def test_adapta_a09_resumen_no_etario_a_encabezados_agrupados(self):
        tabla = {
            'columnas_adicionales': [
                {'grupo': 'Interconsultas por origen', 'label': 'Total'},
                {'grupo': 'Interconsultas por origen', 'label': 'APS'},
                {'grupo': 'Pertinencia', 'label': 'Total'},
            ],
            'filas': [{'tipo_control': 'Endodoncia'}],
            'filas_adicionales': [{
                'tipo_control': 'Endodoncia', 'valores_columnas': ['30', '30', '28'],
            }],
        }

        matriz = _matriz_tabular_rem(tabla)

        self.assertEqual(matriz['grupos'], [
            {'nombre': 'Interconsultas por origen', 'columnas': ['Total', 'APS']},
            {'nombre': 'Pertinencia', 'columnas': ['Total']},
        ])
        self.assertEqual(matriz['filas'], [{
            'actividad': 'Endodoncia', 'valores': ['30', '30', '28'],
        }])

    def test_adapta_a08_a_matriz_horizontal_segun_desglose_etario(self):
        tabla = {'filas': [
            {
                'tipo_control': 'Atención Médica', 'profesional': '', 'total': '8',
                'rango_etario': '0 - 4 años', 'total_rango': '3',
                'tiene_desglose_sexo_etario': True,
                'masculino_rango': '1', 'femenino_rango': '2',
                'masculino_total': '4', 'femenino_total': '4',
            },
            {
                'tipo_control': 'Atención Médica', 'profesional': '', 'total': '8',
                'rango_etario': '5 - 9 años', 'total_rango': '5',
                'tiene_desglose_sexo_etario': True,
                'masculino_rango': '2', 'femenino_rango': '3',
                'masculino_total': '4', 'femenino_total': '4',
            },
        ],
            'columnas_adicionales': [
                {'grupo': 'Beneficiarios', 'label': ''},
                {'grupo': 'Procedencia', 'label': 'SAPU/SAR/SUR'},
            ],
            'filas_adicionales': [{
                'tipo_control': 'Atención Médica', 'profesional': '',
                'valores_columnas': ['8', '2'],
            }],
        }

        matriz = _matriz_etaria_horizontal(tabla)

        self.assertEqual(matriz['rangos_info'], [
            {'nombre': '0 - 4 años', 'doble': True},
            {'nombre': '5 - 9 años', 'doble': True},
        ])
        self.assertEqual(matriz['filas'][0]['valores_rangos'], [
            ('1', '2'), ('2', '3'),
        ])
        self.assertEqual(matriz['filas'][0]['hombres'], '4')
        self.assertEqual(matriz['filas'][0]['mujeres'], '4')
        self.assertEqual(matriz['grupos_adicionales'], [
            {'nombre': 'Beneficiarios', 'columnas': [''], 'indices': [0]},
            {'nombre': 'Procedencia', 'columnas': ['SAPU/SAR/SUR'], 'indices': [1]},
        ])
        self.assertEqual(matriz['filas'][0]['valores_adicionales'], ['8', '2'])

    def test_adapta_a07_a_matriz_horizontal_con_bloques_del_excel(self):
        tabla = {
            'filas': [{
                'tipo_control': 'Pediatría',
                'total': '12',
                'rango_etario': '0 - 4 años',
                'total_rango': '5',
                'hombres_total': '7',
                'mujeres_total': '5',
                'valores_adicionales': ['4', '2', '2', '0', '1', '1', '3', '2', '1', '1', '2', '2'],
            }, {
                'tipo_control': 'Pediatría',
                'total': '12',
                'rango_etario': '5 - 9 años',
                'total_rango': '7',
                'hombres_total': '7',
                'mujeres_total': '5',
                'valores_adicionales': ['4', '2', '2', '0', '1', '1', '3', '2', '1', '1', '2', '2'],
            }],
            'rangos_info': [
                {'nombre': '0 - 4 años'}, {'nombre': '5 - 9 años'},
            ],
            'columnas_adicionales': [
                {'label': 'Hombres'}, {'label': 'Mujeres'},
                {'label': 'Menores de 18 años | Total'},
                {'label': 'Menores de 18 años | APS'},
                {'label': 'Menores de 18 años | Hospital'},
                {'label': 'Menores de 18 años | Urgencia'},
                {'label': 'De 18 y más años | Total'},
                {'label': 'De 18 y más años | APS'},
                {'label': 'De 18 y más años | Hospital'},
                {'label': 'De 18 y más años | Urgencia'},
                {'label': 'Consultas resueltas por Médico General | Menor de 18'},
                {'label': 'Consultas resueltas por Médico General | 18 y más'},
            ],
            'filas_adicionales': [{
                'tipo_control': 'Pediatría', 'profesional': '',
                'valores_columnas': ['7', '5', '4', '2', '2', '0', '1', '1', '3', '2', '1', '1', '2', '2'],
            }],
        }

        matriz = _matriz_rem_a07(tabla)

        self.assertEqual(matriz['grupos_adicionales'][0], {
            'nombre': 'Beneficiarios', 'columnas': ['Hombres', 'Mujeres'],
        })
        self.assertEqual(len(matriz['grupos_adicionales'][1]['columnas']), 8)
        self.assertEqual(len(matriz['grupos_adicionales'][2]['columnas']), 2)
        self.assertEqual(matriz['filas'][0]['valores_rangos'], ['5', '7'])
        self.assertEqual(matriz['filas'][0]['valores_adicionales'], [
            '4', '2', '2', '0', '1', '1', '3', '2', '1', '1', '2', '2',
        ])

    def test_adapta_filas_a06_a_matriz_horizontal_por_profesional_y_rango(self):
        tabla = {
            'filas': [
                {
                    'tipo_control': 'Controles Salud Mental',
                    'profesional': 'Médico/a',
                    'total': '135',
                    'rango_etario': '0 - 4 años',
                    'total_rango': '2',
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': '1',
                    'femenino_rango': '1',
                    'femenino_total': '109',
                },
                {
                    'tipo_control': 'Controles Salud Mental',
                    'profesional': 'Médico/a',
                    'total': '135',
                    'rango_etario': '5 - 9 años',
                    'total_rango': '4',
                    'tiene_desglose_sexo_etario': True,
                    'masculino_rango': '3',
                    'femenino_rango': '1',
                    'femenino_total': '109',
                },
            ],
            'columnas_adicionales': [
                {'key': 'beneficiarios', 'label': 'Beneficiarios'},
                {'key': 'migrantes', 'label': 'Migrantes'},
            ],
            'filas_adicionales': [
                {
                    'tipo_control': 'Controles Salud Mental',
                    'profesional': 'Médico/a',
                    'valores_columnas': ['135', '1'],
                },
                {
                    'tipo_control': 'Controles Salud Mental',
                    'profesional': 'Médico/a',
                    'valores_columnas': ['135', '1'],
                },
            ],
        }

        _completar_totales_sexo_a06(tabla)
        tabla['filas'] = [tabla['filas'][0]]
        matriz = _matriz_rem_a06(tabla)

        self.assertEqual(
            matriz['rangos_info'],
            [{'nombre': '0 - 4 años', 'doble': True}],
        )
        self.assertEqual(
            matriz['filas'],
            [{
                'actividad': 'Controles Salud Mental',
                'profesional': 'Médico/a',
                'ambos': '135',
                'hombres': '4',
                'mujeres': '2',
                'valores_rangos': [('1', '1')],
                'valores_adicionales': ['135', '1'],
            }],
        )
        self.assertEqual(matriz['columnas_adicionales'], ['Beneficiarios', 'Migrantes'])

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a07_muestra_especialidades_y_bloques_propios_de_la_hoja(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a07', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a07.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026,
            mes=6,
            serie='REM Serie A',
        )
        seccion = 'SECCIÓN A : CONSULTAS MÉDICAS DE ESPECIALIDAD'
        listar_hojas_mock.return_value = [{'codigo': 'A07', 'titulo': 'REM-07 Atención de Especialidades'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-07 Atención de Especialidades',
            'rangos_etarios': ['0 - 4 años'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'ESPECIALIDADES Y SUB-ESPECIALIDADES',
                    'es_rem_a07': True,
                    'rangos_info': [{'nombre': '0 - 4 años'}],
                    'columnas_adicionales': [
                        {'label': label} for label in [
                            'Hombres', 'Mujeres', 'Menores | Total', 'Menores | APS',
                            'Menores | Hospital', 'Menores | Urgencia', 'Adultos | Total',
                            'Adultos | APS', 'Adultos | Hospital', 'Adultos | Urgencia',
                            'Menores de 18 años', 'De 18 y más años',
                        ]
                    ],
                    'filas': [{
                        'tipo_control': 'Pediatría', 'profesional': '', 'total': '12',
                        'rango_etario': '0 - 4 años', 'total_rango': '5',
                    }],
                    'filas_adicionales': [{
                        'tipo_control': 'Pediatría', 'profesional': '',
                        'valores_columnas': ['7', '5', '4', '2', '2', '0', '1', '0', '1', '0', '3', '2'],
                    }],
                }],
            }],
        }

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A07', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Especialidad y subespecialidad')
        self.assertContains(response, 'Consultas nuevas según origen')
        self.assertContains(response, 'Consultas resueltas por Médico General')
        self.assertContains(response, 'Pediatría')
        self.assertContains(response, '>12</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_rangos_y_columnas_complementarias(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026,
            mes=6,
            serie='REM Serie A',
        )
        seccion = 'SECCIÓN A.1: ATENCIONES DE URGENCIA'
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08 Atención de Urgencia'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-A08 Atención de Urgencia',
            'rangos_etarios': ['0 - 4 años'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'TIPO DE ATENCIÓN',
                    'filas': [{
                        'tipo_control': 'Atención Médica', 'profesional': '', 'total': '8',
                        'rango_etario': '0 - 4 años', 'total_rango': '3',
                        'tiene_desglose_sexo_etario': True,
                        'masculino_rango': '1', 'femenino_rango': '2',
                        'masculino_total': '4', 'femenino_total': '4',
                    }],
                    'columnas_adicionales': [
                        {'key': 'beneficiarios', 'grupo': 'Beneficiarios', 'label': ''},
                        {'key': 'sapu', 'grupo': 'Procedencia', 'label': 'SAPU/SAR/SUR'},
                    ],
                    'filas_adicionales': [{
                        'tipo_control': 'Atención Médica', 'profesional': '',
                        'valores_columnas': ['8', '2'],
                    }],
                }],
            }],
        }

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, '0 - 4 años')
        self.assertContains(response, 'Beneficiarios')
        self.assertContains(response, 'Procedencia')
        self.assertContains(response, 'SAPU/SAR/SUR')
        self.assertContains(response, 'Atención Médica')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a09_muestra_encabezados_agrupados_sin_rangos(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a09', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a09.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026,
            mes=6,
            serie='REM Serie A',
        )
        seccion = 'SECCIÓN D: INTERCONSULTAS'
        listar_hojas_mock.return_value = [{'codigo': 'A09', 'titulo': 'REM-A09 Salud Bucal'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-A09 Salud Bucal',
            'rangos_etarios': ['Sin desglose etario'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'Especialidad',
                    'es_rem_a09_tabular': True,
                    'filas': [{'tipo_control': 'Endodoncia', 'profesional': ''}],
                    'columnas_adicionales': [
                        {'grupo': 'Interconsultas generadas según origen', 'label': 'Total'},
                        {'grupo': 'Interconsultas generadas según origen', 'label': 'APS'},
                    ],
                    'filas_adicionales': [{
                        'tipo_control': 'Endodoncia', 'profesional': '',
                        'valores_columnas': ['30', '30'],
                    }],
                }],
            }],
        }

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A09', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Interconsultas generadas según origen')
        self.assertContains(response, '>Total</th>')
        self.assertContains(response, '>APS</th>')
        self.assertContains(response, 'Endodoncia')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a11_muestra_procesados_y_reactivos_por_rango(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a11', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a11.xlsm', nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        seccion = 'SECCIÓN A.1: EXAMEN VDRL'
        listar_hojas_mock.return_value = [{'codigo': 'A11', 'titulo': 'REM-A11 Exámenes'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-A11 Exámenes', 'rangos_etarios': ['20 - 24 años'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'GRUPO DE PESQUISA',
                    'filas': [{
                        'tipo_control': 'Gestantes primer trimestre', 'profesional': '',
                        'total': '8', 'procesados_total': '8', 'reactivos_total': '2',
                        'rango_etario': '20 - 24 años', 'total_rango': '5',
                        'procesados_rango': '5', 'reactivos_rango': '2',
                    }],
                }],
            }],
        }
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A11', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, '>Procesados</th>')
        self.assertContains(response, '>Reactivos</th>')
        self.assertContains(response, 'Gestantes primer trimestre')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a11a_muestra_resumen_de_seccion_no_etaria(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a11a', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a11a.xlsm', nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        seccion = 'SECCIÓN B: NIÑOS Y NIÑAS EXPUESTOS'
        listar_hojas_mock.return_value = [{'codigo': 'A11a', 'titulo': 'REM-A11a Transmisión Vertical'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-A11a Transmisión Vertical', 'rangos_etarios': ['Sin desglose etario'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'Resumen de la sección', 'es_rem_tabular': True,
                    'filas': [{'tipo_control': 'Recién nacidos expuestos', 'profesional': ''}],
                    'columnas_adicionales': [
                        {'grupo': 'TOTAL', 'label': ''},
                        {'grupo': 'Pueblos Originarios', 'label': ''},
                        {'grupo': 'Migrantes', 'label': ''},
                    ],
                    'filas_adicionales': [{
                        'tipo_control': 'Recién nacidos expuestos', 'profesional': '',
                        'valores_columnas': ['2', '1', '0'],
                    }],
                }],
            }],
        }
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A11a', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Pueblos Originarios')
        self.assertContains(response, 'Migrantes')
        self.assertContains(response, 'Recién nacidos expuestos')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a06_muestra_matriz_horizontal_con_datos_de_seccion(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a06', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a06.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026,
            mes=6,
            serie='REM Serie A',
        )
        seccion = 'SECCIÓN A.1: CONTROLES DE ATENCIÓN PRIMARIA / ESPECIALIDADES'
        listar_hojas_mock.return_value = [{'codigo': 'A06', 'titulo': 'REM-06 Salud Mental'}]
        analizar_archivo_mock.return_value = {
            'titulo': 'REM-06 Salud Mental',
            'rangos_etarios': ['0 - 4 años'],
            'secciones': [{
                'titulo': seccion,
                'tablas': [{
                    'titulo': 'ACTIVIDAD',
                    'filas': [{
                        'tipo_control': 'Controles Salud Mental',
                        'profesional': 'Médico/a',
                        'total': '135',
                        'rango_etario': '0 - 4 años',
                        'total_rango': '2',
                        'tiene_desglose_sexo_etario': True,
                        'masculino_rango': '1',
                        'femenino_rango': '1',
                        'masculino_total': '0',
                        'femenino_total': '0',
                    }],
                }],
            }],
        }

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id,
            'hoja': 'A06',
            'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'colspan="3" style="text-align: center;">TOTAL</th>')
        self.assertContains(response, '<th rowspan="2">Actividad</th>')
        self.assertContains(response, '<th rowspan="2">Profesional</th>')
        self.assertContains(response, '<th colspan="2" style="text-align: center;">0 - 4 años</th>')
        self.assertContains(response, '>Hombres</th>')
        self.assertContains(response, '>Mujeres</th>')
        self.assertContains(response, 'Controles Salud Mental')
        self.assertContains(response, 'Médico/a')
        self.assertContains(response, '0 - 4 años')

class DashboardProgresionREMTests(TestCase):
    def setUp(self):
        self.client = Client()
        user = User.objects.create_user(username='dashboard_rem_test', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        self.client.force_login(user)
        self.archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-dashboard.xlsx',
            nombre_original='REM febrero.xlsx',
            ano=2026,
            mes=2,
        )
        self.detalle = {
            'secciones': [
                {
                    'titulo': 'SECCIÓN A: Controles de salud',
                    'tablas': [{
                        'filas': [
                            {
                                'tipo_control': 'Control cumplido',
                                'total': '10',
                                'total_rango': '10',
                            },
                            {
                                'tipo_control': 'Control no cumplido',
                                'total': '8',
                                'total_rango': '8',
                            },
                            {
                                'tipo_control': 'Sin meta',
                                'total': '20',
                                'total_rango': '20',
                            },
                        ],
                    }],
                },
                {
                    'titulo': 'SECCIÓN B: Controles ciclo vital',
                    'tablas': [{
                        'filas': [{
                            'tipo_control': 'Control en riesgo',
                            'total': '9',
                            'total_rango': '9',
                        }],
                    }],
                },
            ],
        }

    def _crear_meta(self, seccion, tipo_control, valor):
        MetaMensualProgresionREM.objects.create(
            ano=2026,
            mes=2,
            hoja='A01',
            seccion=seccion,
            tipo_control=tipo_control,
            valor_meta=valor,
        )

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_dashboard_evalua_avance_por_seccion_y_omite_controles_sin_meta(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.return_value = self.detalle
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control cumplido', 10)
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control no cumplido', 10)
        self._crear_meta('SECCIÓN B: Controles ciclo vital', 'Control en riesgo', 10)

        response = self.client.get(reverse('dashboard'), {
            'ano': 2026,
            'mes': 2,
            'hoja': 'A01',
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.context['total_indicadores'], 3)
        self.assertEqual(response.context['cumplidas_count'], 1)
        self.assertEqual(response.context['en_riesgo_count'], 1)
        self.assertEqual(response.context['no_cumplidas_count'], 1)
        self.assertEqual(response.context['promedio_cumplimiento'], 90)
        self.assertContains(response, 'class="dashboard-progress-track"')
        self.assertNotContains(response, 'id="chartBarras"')
        self.assertEqual(
            [item['ancho_avance'] for item in response.context['mediciones']],
            [100, 80, 90],
        )
        self.assertNotIn(
            'Sin meta',
            [item['tipo_control'] for item in response.context['mediciones']],
        )

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_dashboard_filtra_por_seccion_y_hoja(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.return_value = self.detalle
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control cumplido', 10)
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control no cumplido', 10)
        self._crear_meta('SECCIÓN B: Controles ciclo vital', 'Control en riesgo', 10)

        response = self.client.get(reverse('dashboard'), {
            'ano': 2026,
            'mes': 2,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.context['total_indicadores'], 2)
        self.assertEqual(
            {item['seccion'] for item in response.context['mediciones']},
            {'SECCIÓN A: Controles de salud'},
        )
        self.assertContains(response, 'Hoja REM:')
        self.assertContains(response, 'SECCIÓN A: Controles de salud')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_exportaciones_respetan_mes_hoja_y_seccion_del_avance(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.return_value = self.detalle
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control cumplido', 10)
        self._crear_meta('SECCIÓN A: Controles de salud', 'Control no cumplido', 10)
        self._crear_meta('SECCIÓN B: Controles ciclo vital', 'Control en riesgo', 10)
        parametros = {
            'ano': 2026,
            'mes': 2,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
        }

        respuesta_csv = self.client.get(reverse('exportar_csv'), parametros)
        filas_csv = list(csv.reader(
            respuesta_csv.content.decode('utf-8-sig').splitlines(),
            delimiter=';',
        ))
        self.assertEqual(respuesta_csv.status_code, 200)
        self.assertEqual(len(filas_csv), 3)
        self.assertEqual({fila[2] for fila in filas_csv[1:]}, {'A01'})
        self.assertEqual(
            {fila[3] for fila in filas_csv[1:]},
            {'SECCIÓN A: Controles de salud'},
        )
        self.assertEqual(
            {fila[4] for fila in filas_csv[1:]},
            {'Control cumplido', 'Control no cumplido'},
        )
        self.assertNotIn('Control en riesgo', respuesta_csv.content.decode('utf-8-sig'))

        respuesta_excel = self.client.get(reverse('exportar_excel'), parametros)
        libro = openpyxl.load_workbook(BytesIO(respuesta_excel.content), read_only=True)
        filas_excel = list(libro.active.iter_rows(min_row=6, values_only=True))
        self.assertEqual(respuesta_excel.status_code, 200)
        self.assertEqual(len(filas_excel), 2)
        self.assertEqual(
            {fila[0] for fila in filas_excel},
            {'SECCIÓN A: Controles de salud'},
        )
        self.assertEqual(
            {fila[1] for fila in filas_excel},
            {'Control cumplido', 'Control no cumplido'},
        )


class ProgresionREMTests(TestCase):
    def setUp(self):
        self.client = Client()
        user = User.objects.create_user(username='progresion_test', password='password123')
        user.perfil.rol = 'GESTOR_INFORMACION'
        user.perfil.save()
        self.client.force_login(user)
        self.archivo_enero = ArchivoREM.objects.create(
            archivo='rem_uploads/test-enero.xlsx',
            nombre_original='REM enero.xlsx',
            ano=2026,
            mes=1,
        )
        self.archivo_febrero = ArchivoREM.objects.create(
            archivo='rem_uploads/test-febrero.xlsx',
            nombre_original='REM febrero.xlsx',
            ano=2026,
            mes=2,
        )
        self.detalles_por_archivo = {
            self.archivo_enero.id: self._detalle(4, 6),
            self.archivo_febrero.id: self._detalle(5, 7),
        }

    @staticmethod
    def _detalle(total_rango_1, total_rango_2):
        return {
            'secciones': [
                {
                    'titulo': 'SECCIÓN A: Controles de salud',
                    'tablas': [{
                        'filas': [
                            {
                                'tipo_control': 'Control cardiovascular',
                                'total': '10',
                                'total_rango': str(total_rango_1),
                            },
                            {
                                'tipo_control': 'Control cardiovascular',
                                'total': '10',
                                'total_rango': str(total_rango_2),
                            },
                        ],
                    }],
                },
                {
                    'titulo': 'SECCIÓN B: Controles ciclo vital',
                    'tablas': [{
                        'filas': [{
                            'tipo_control': 'Control infantil',
                            'total': '3',
                            'total_rango': '3',
                        }],
                    }],
                },
            ],
        }

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_muestra_todas_las_secciones_y_calcula_avance_del_mes(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.side_effect = (
            lambda archivo, _hoja: self.detalles_por_archivo[archivo.id]
        )
        MetaMensualProgresionREM.objects.create(
            ano=2026,
            mes=2,
            hoja='A01',
            seccion='SECCIÓN A: Controles de salud',
            tipo_control='Control cardiovascular',
            valor_meta=18,
        )

        response = self.client.get(reverse('rem_progresion'), {
            'archivo': self.archivo_febrero.id,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
            'tipo_control': 'Control cardiovascular',
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(len(response.context['progresiones']), 1)
        self.assertEqual(response.context['progresiones'][0]['total'], Decimal('12'))
        self.assertAlmostEqual(response.context['progresiones'][0]['porcentaje'], 66.6667, places=3)
        self.assertContains(response, 'Avance mensual')
        self.assertContains(response, 'id="chart-0"')
        self.assertContains(response, 'width: 66.67%;')
        self.assertContains(response, '67% de avance')
        self.assertContains(response, 'Realizado: 12 de 18 (meta)')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_muestra_todos_los_controles_cuando_no_se_filtra_seccion(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.side_effect = (
            lambda archivo, _hoja: self.detalles_por_archivo[archivo.id]
        )

        response = self.client.get(reverse('rem_progresion'), {
            'archivo': self.archivo_febrero.id,
            'hoja': 'A01',
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            {
                (item['seccion'], item['tipo_control'])
                for item in response.context['progresiones']
            },
            {
                ('SECCIÓN A: Controles de salud', 'Control cardiovascular'),
                ('SECCIÓN B: Controles ciclo vital', 'Control infantil'),
            },
        )
        self.assertContains(response, 'SECCIÓN A: Controles de salud')
        self.assertContains(response, 'SECCIÓN B: Controles ciclo vital')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_guarda_meta_mensual_para_la_seccion_y_control(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.side_effect = (
            lambda archivo, _hoja: self.detalles_por_archivo[archivo.id]
        )

        response = self.client.post(reverse('rem_progresion'), {
            'archivo': self.archivo_febrero.id,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
            'tipo_control': 'Control cardiovascular',
            'meta_seccion': 'SECCIÓN A: Controles de salud',
            'meta_tipo_control': 'Control cardiovascular',
            'valor_meta': '100',
        })

        self.assertEqual(response.status_code, 302)
        meta = MetaMensualProgresionREM.objects.get(
            ano=2026,
            mes=2,
            hoja='A01',
            seccion='SECCIÓN A: Controles de salud',
            tipo_control='Control cardiovascular',
        )
        self.assertEqual(meta.valor_meta, Decimal('100'))

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_metas_mensuales_son_independientes_entre_meses(
        self,
        analizar_archivo_mock,
        listar_hojas_mock,
        _storage_exists_mock,
    ):
        listar_hojas_mock.return_value = [{
            'codigo': 'A01',
            'titulo': 'REM-01 Controles de salud',
        }]
        analizar_archivo_mock.side_effect = (
            lambda archivo, _hoja: self.detalles_por_archivo[archivo.id]
        )
        criterios = {
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
            'tipo_control': 'Control cardiovascular',
            'meta_seccion': 'SECCIÓN A: Controles de salud',
            'meta_tipo_control': 'Control cardiovascular',
            'valor_meta': '100',
        }

        self.client.post(
            reverse('rem_progresion'),
            {'archivo': self.archivo_enero.id, **criterios},
        )
        self.client.post(
            reverse('rem_progresion'),
            {'archivo': self.archivo_febrero.id, **criterios, 'valor_meta': '200'},
        )

        self.assertEqual(
            MetaMensualProgresionREM.objects.get(mes=1).valor_meta,
            Decimal('100'),
        )
        self.assertEqual(
            MetaMensualProgresionREM.objects.get(mes=2).valor_meta,
            Decimal('200'),
        )
