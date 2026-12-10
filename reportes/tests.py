from django.test import TestCase, Client
from django.contrib.auth.models import User
from django.core.cache import cache
from django.urls import reverse
from decimal import Decimal
from io import BytesIO
from unittest.mock import call, patch
import csv
import openpyxl
from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM
from rem_loader.models import (
    ArchivoREM,
    RegistroMedicionREM,
    MetaProgresionREM,
    MetaMensualProgresionREM,
)
from rem_loader.services import procesar_archivo_rem
from rem_loader.analysis import parsear_hoja_rem, listar_hojas_rem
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

    @patch('reportes.views._datos_avance_exportacion')
    def test_jefe_exporta_formato_avance_de_hoja_asignada(self, datos_exportacion_mock):
        programa_a01 = ProgramaSalud.objects.create(codigo='REM-A01', nombre='Controles de Salud')
        self.jefe.perfil.rol = 'JEFE_PROGRAMA'
        self.jefe.perfil.programa_asignado = programa_a01
        self.jefe.perfil.save()
        datos_exportacion_mock.return_value = (
            2026,
            1,
            'A01',
            '',
            [{
                'seccion': 'SECCION A',
                'tipo_control': 'Control A01',
                'total': 90,
                'meta': 80,
                'porcentaje': Decimal('112.5'),
                'cumplida': True,
                'en_riesgo': False,
            }],
        )

        self.client.login(username='jefe_test', password='password123')
        response = self.client.get(
            reverse('exportar_csv'),
            {'ano': 2026, 'mes': 1, 'hoja': 'A01'},
        )
        contenido = response.content.decode('utf-8-sig')
        filas = list(csv.reader(contenido.splitlines(), delimiter=';'))

        self.assertEqual(response.status_code, 200)
        self.assertEqual(len(filas), 2)
        self.assertIn('Hoja_REM', contenido)
        self.assertIn('Avance_Mensual_Pct', contenido)
        self.assertIn('A01', contenido)
        self.assertIn('Control A01', contenido)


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

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a19a_conserva_jerarquia_area_y_profesional(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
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
        matriz = _matriz_etaria_horizontal(tabla)

        user = User.objects.create_user(username='analisis_a19a_jerarquia', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a19a-jerarquia.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        listar_hojas_mock.return_value = [{'codigo': 'A19A', 'titulo': 'REM-A19a Promoción'}]
        analizar_archivo_mock.return_value = detalle
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A19A',
            'seccion': 'SECCIÓN A.1: CONSEJERÍAS INDIVIDUALES',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Actividad física')
        self.assertContains(response, 'Médico/a')
        self.assertEqual([c['grupo'] for c in tabla['columnas_adicionales']], ['Migrantes'])
        self.assertEqual(tabla['filas_adicionales'][0]['valores_columnas'], ['2'])
        self.assertEqual(matriz['columnas_etiqueta'], ['ÁREAS TEMÁTICAS', 'PROFESIONAL'])
        self.assertEqual(matriz['filas'][0]['etiquetas'][0]['nombre'], 'Actividad física')
        self.assertEqual(matriz['filas'][0]['etiquetas'][1]['nombre'], 'Médico/a')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a27_conserva_categoria_y_subcategorias_en_columnas_separadas(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A27'
        hoja['A6'] = 'REM-27 Educación para la salud'
        hoja['A8'] = 'SECCIÓN A: PERSONAS QUE INGRESAN A EDUCACIÓN GRUPAL'
        hoja['A9'] = 'ÁREAS TEMÁTICAS DE PREVENCIÓN'
        hoja['D9'] = 'TOTAL'
        hoja['A11'] = 'Educación en grupo'
        hoja['B11'] = 'Nutrición'
        hoja['C11'] = 'Riesgo de malnutrición por exceso'
        hoja['D11'] = 4
        hoja['B12'] = 'Nutrición'
        hoja['C12'] = 'Alimentación saludable'
        hoja['D12'] = 3
        hoja['B13'] = 'Salud bucodental'
        hoja['D13'] = 2

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]
        matriz = _matriz_tabular_rem(tabla)

        user = User.objects.create_user(username='analisis_a27_jerarquia', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a27-jerarquia.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        listar_hojas_mock.return_value = [{'codigo': 'A27', 'titulo': 'REM-27 Educación'}]
        analizar_archivo_mock.return_value = detalle
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A27',
            'seccion': 'SECCIÓN A: PERSONAS QUE INGRESAN A EDUCACIÓN GRUPAL',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, '<td rowspan="3"', html=False)
        self.assertContains(response, 'Educación en grupo')
        self.assertContains(response, 'Riesgo de malnutrición por exceso')
        self.assertEqual(
            [fila['categorias_jerarquicas'] for fila in tabla['filas']],
            [
                ['Educación en grupo', 'Nutrición', 'Riesgo de malnutrición por exceso'],
                ['Educación en grupo', 'Nutrición', 'Alimentación saludable'],
                ['Educación en grupo', 'Salud bucodental', ''],
            ],
        )
        self.assertEqual(matriz['columnas_etiqueta'], [
            'ÁREAS TEMÁTICAS DE PREVENCIÓN', '', '',
        ])
        self.assertEqual(matriz['filas'][0]['etiquetas'][0]['rowspan'], 3)
        self.assertEqual(matriz['filas'][0]['etiquetas'][1]['rowspan'], 2)
        self.assertFalse(matriz['filas'][1]['etiquetas'][0]['mostrar'])
        self.assertEqual(matriz['filas'][2]['valores'], ['2'])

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

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a23_conserva_diagnostico_y_grados_en_columnas_separadas(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A23'
        hoja['A6'] = 'REM-23 Salas IRA, ERA y mixtas'
        seccion = 'SECCIÓN B: INGRESO CRÓNICO SEGÚN DIAGNÓSTICO'
        hoja['A8'] = seccion
        hoja['A9'] = 'DIAGNÓSTICO O PROGRAMA'
        hoja['C9'] = 'TOTAL'
        hoja['F9'] = 'RANGO ETARIO Y SEXO'
        hoja['F10'] = 'Menor de 1 año'
        hoja['H10'] = '1 - 4 años'
        for col, value in ((3, 'Ambos Sexos'), (4, 'Hombres'), (5, 'Mujeres'),
                           (6, 'Hombres'), (7, 'Mujeres'), (8, 'Hombres'), (9, 'Mujeres')):
            hoja.cell(11, col, value)
        hoja['A12'] = 'Síndrome bronquial obstructivo recurrente (SBOR)'
        hoja['B12'] = 'Leve'
        hoja['C12'] = 3
        hoja['A13'] = 'Síndrome bronquial obstructivo recurrente (SBOR)'
        hoja['B13'] = 'Moderado'
        hoja['C13'] = 1
        hoja['A14'] = 'Asma bronquial'
        hoja['B14'] = 'Leve'
        hoja['C14'] = 4

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]
        matriz = _matriz_tabular_rem(tabla)

        user = User.objects.create_user(username='analisis_a23_jerarquia', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a23-jerarquia.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        listar_hojas_mock.return_value = [{'codigo': 'A23', 'titulo': 'REM-23 Respiratorio'}]
        analizar_archivo_mock.return_value = detalle
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A23', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertTrue(tabla['es_rem_tabular'])
        self.assertEqual(matriz['filas'][0]['etiquetas'][0]['rowspan'], 2)
        self.assertEqual(matriz['filas'][0]['etiquetas'][1]['nombre'], 'Leve')
        self.assertContains(response, '<td rowspan="2"', html=False)
        self.assertContains(response, 'Síndrome bronquial obstructivo recurrente (SBOR)')
        self.assertContains(response, 'Moderado')

    def test_a29_agrupa_encabezados_sin_valores_con_sus_actividades(self):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A29'
        hoja['A6'] = 'REM-29 Programa de resolutividad'
        hoja['A8'] = 'SECCIÓN A: PROGRAMA DE RESOLUTIVIDAD'
        hoja['A9'] = 'CONSULTAS'
        hoja['B9'] = 'TOTAL'
        hoja['B10'] = 'Ambos Sexos'
        hoja['C10'] = 'Hombres'
        hoja['D10'] = 'Mujeres'
        hoja['A11'] = 'Consultas médicas de especialidades'
        hoja['A12'] = 'Oftalmología/UAPO'
        hoja['B12'] = 3
        hoja['A13'] = 'Otorrinolaringología/UAPORRINO'
        hoja['B13'] = 2
        hoja['A14'] = 'Consultas otros profesionales'
        hoja['A15'] = 'Tecnólogo/a médico/a consulta por vicio de refracción'
        hoja['B15'] = 1
        hoja['A16'] = 'TOTAL'
        hoja['B16'] = 6

        tabla = parsear_hoja_rem(hoja)['secciones'][0]['tablas'][0]
        matriz = _matriz_tabular_rem(tabla)

        self.assertEqual(matriz['columnas_etiqueta'], ['CONSULTAS', ''])
        self.assertEqual(
            [fila['categorias_jerarquicas'] for fila in tabla['filas']],
            [
                ['Consultas médicas de especialidades', 'Oftalmología/UAPO'],
                ['Consultas médicas de especialidades', 'Otorrinolaringología/UAPORRINO'],
                ['Consultas otros profesionales', 'Tecnólogo/a médico/a consulta por vicio de refracción'],
                ['TOTAL', ''],
            ],
        )
        self.assertEqual(matriz['filas'][0]['etiquetas'][0]['rowspan'], 2)
        self.assertEqual(matriz['filas'][2]['etiquetas'][0]['rowspan'], 1)

    def test_a28_y_a30_conservan_encabezados_etarios_sin_jerarquia_falsa(self):
        hojas = []
        hoja_a28 = openpyxl.Workbook().active
        hoja_a28.title = 'A28'
        hoja_a28['A6'] = 'REM-28 Rehabilitación integral'
        hoja_a28['A8'] = 'SECCIÓN A.1: INGRESOS Y EGRESOS'
        hoja_a28['A9'] = 'TIPO DE INGRESO'
        hoja_a28['B9'] = 'TOTAL'
        hoja_a28['E9'] = 'RANGO ETARIO Y SEXO'
        hoja_a28['E10'] = 'Menor de 1 año'
        hoja_a28['B10'] = 'Ambos Sexos'
        hoja_a28['C10'] = 'Hombres'
        hoja_a28['D10'] = 'Mujeres'
        hoja_a28['E11'] = 'Hombres'
        hoja_a28['F11'] = 'Mujeres'
        hoja_a28['A12'] = 'Ingresos'
        hoja_a28['B12'] = 5
        hoja_a28['E12'] = 1
        hojas.append(hoja_a28)

        hoja_a30 = openpyxl.Workbook().active
        hoja_a30.title = 'A30'
        hoja_a30['A6'] = 'REM-30 Atenciones por telemedicina'
        hoja_a30['A8'] = 'SECCIÓN A: TELEINTERCONSULTA DE ESPECIALIDAD'
        hoja_a30['A9'] = 'Especialidades'
        hoja_a30['B9'] = 'Teleinterconsulta médica nueva'
        hoja_a30['B10'] = '0 - 14 años'
        hoja_a30['D10'] = '15 - 17 años'
        hoja_a30['B11'] = 'Hombres'
        hoja_a30['C11'] = 'Mujeres'
        hoja_a30['D11'] = 'Hombres'
        hoja_a30['E11'] = 'Mujeres'
        hoja_a30['A12'] = 'Pediatría'
        hoja_a30['B12'] = 2
        hojas.append(hoja_a30)

        for hoja in hojas:
            tabla = parsear_hoja_rem(hoja)['secciones'][0]['tablas'][0]
            matriz = _matriz_tabular_rem(tabla)

            self.assertEqual(len(matriz['columnas_etiqueta']), 1)
            self.assertEqual(
                matriz['columnas_etiqueta'][0],
                'TIPO DE INGRESO' if hoja.title == 'A28' else 'Especialidades',
            )
            self.assertTrue(matriz['grupos'])
            self.assertEqual(matriz['filas'][0]['actividad'], (
                'Ingresos' if hoja.title == 'A28' else 'Pediatría'
            ))

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a30ar_y_a31_se_muestran_en_matriz_horizontal(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        hoja_a30ar = openpyxl.Workbook().active
        hoja_a30ar.title = 'A30AR'
        hoja_a30ar['A6'] = 'REM-A30 AR: Atención y orientación de salud a distancia'
        seccion_a30ar = 'SECCION A1: TELEINTERCONSULTA DE ESPECIALIDAD MEDICA'
        hoja_a30ar['A8'] = seccion_a30ar
        hoja_a30ar['A9'] = 'ESPECIALIDADES'
        hoja_a30ar['B9'] = 'TOTAL TELEINTERCONSULTAS'
        hoja_a30ar['F9'] = 'TELEINTERCONSULTA AMBULATORIA NUEVA'
        hoja_a30ar['B10'] = 'Menores de 15 años'
        hoja_a30ar['D10'] = '15 y más años'
        hoja_a30ar['F10'] = 'Menores de 15 años'
        hoja_a30ar['H10'] = '15 y más años'
        for column, value in enumerate(
            ('Hombres', 'Mujeres', 'Hombres', 'Mujeres',
             'Hombres', 'Mujeres', 'Hombres', 'Mujeres'),
            start=2,
        ):
            hoja_a30ar.cell(11, column, value)
        hoja_a30ar['A12'] = 'TOTAL'
        hoja_a30ar['B12'] = 0
        hoja_a30ar['C12'] = 0
        hoja_a30ar['A13'] = 'Dermatología'
        hoja_a30ar['B13'] = 0
        hoja_a30ar['C13'] = 0
        hoja_a30ar['A14'] = 0
        hoja_a30ar['B14'] = 0

        hoja_a31 = openpyxl.Workbook().active
        hoja_a31.title = 'A31'
        hoja_a31['A6'] = 'REM-31 Medicina complementaria'
        seccion_a31_a = 'SECCIÓN A: TIPOS DE MEDICINA COMPLEMENTARIA'
        seccion_a31_d = 'SECCIÓN D: ATENCIÓN GRUPAL Y COMUNITARIA'
        hoja_a31['A8'] = seccion_a31_a
        hoja_a31['A9'] = 'TIPO DE MEDICINA COMPLEMENTARIA'
        hoja_a31['C9'] = 'TOTAL'
        hoja_a31['F9'] = 'RANGO ETARIO Y SEXO'
        hoja_a31['F10'] = '0 - 4 años'
        hoja_a31['C11'] = 'Ambos Sexos'
        hoja_a31['D11'] = 'Hombres'
        hoja_a31['E11'] = 'Mujeres'
        hoja_a31['F11'] = 'Hombres'
        hoja_a31['G11'] = 'Mujeres'
        hoja_a31['A12'] = 'Reguladas'
        hoja_a31['B12'] = 'Acupuntura'
        hoja_a31['C12'] = 0
        hoja_a31['B13'] = 'Homeopatía'
        hoja_a31['C13'] = 0
        hoja_a31['A14'] = 'No reguladas'
        hoja_a31['B14'] = 'Apiterapia'
        hoja_a31['C14'] = 0
        hoja_a31['A15'] = 'TOTAL'
        hoja_a31['C15'] = 0
        hoja_a31['A17'] = seccion_a31_d
        hoja_a31['A18'] = 'TIPO DE MEDICINA COMPLEMENTARIA'
        hoja_a31['B18'] = 'TOTAL DE SESIONES GRUPALES'
        hoja_a31['C18'] = 'N° DE PARTICIPANTES'
        hoja_a31['F18'] = 'RANGO ETARIO Y SEXO'
        hoja_a31['F19'] = 'Menos de 10 años'
        hoja_a31['C20'] = 'Ambos Sexos'
        hoja_a31['D20'] = 'Hombres'
        hoja_a31['E20'] = 'Mujeres'
        hoja_a31['F20'] = 'Hombres'
        hoja_a31['G20'] = 'Mujeres'
        hoja_a31['A21'] = 'Arte terapia'
        hoja_a31['C21'] = 0
        hoja_a31['A22'] = 0
        hoja_a31['B22'] = 0

        detalles = [
            ('A30AR', parsear_hoja_rem(hoja_a30ar), seccion_a30ar),
            ('A31', parsear_hoja_rem(hoja_a31), seccion_a31_a),
        ]
        tabla_a30ar = detalles[0][1]['secciones'][0]['tablas'][0]
        matriz_a30ar = _matriz_tabular_rem(tabla_a30ar)
        self.assertTrue(tabla_a30ar['es_rem_tabular'])
        self.assertEqual(len(matriz_a30ar['filas']), 2)
        self.assertEqual(matriz_a30ar['filas'][1]['actividad'], 'Dermatología')
        self.assertEqual(len(matriz_a30ar['grupos']), 2)

        detalle_a31 = detalles[1][1]
        tabla_a31_a = detalle_a31['secciones'][0]['tablas'][0]
        matriz_a31_a = _matriz_tabular_rem(tabla_a31_a)
        self.assertEqual(
            matriz_a31_a['filas'][0]['categorias_jerarquicas'],
            ['Reguladas', 'Acupuntura'],
        )
        self.assertEqual(matriz_a31_a['filas'][0]['etiquetas'][0]['rowspan'], 2)
        tabla_a31_d = detalle_a31['secciones'][1]['tablas'][0]
        matriz_a31_d = _matriz_tabular_rem(tabla_a31_d)
        self.assertEqual(matriz_a31_d['columnas_etiqueta'], [
            'TIPO DE MEDICINA COMPLEMENTARIA',
        ])
        self.assertEqual(
            matriz_a31_d['grupos'][0]['nombre'],
            'TOTAL DE SESIONES GRUPALES',
        )
        self.assertEqual(len(matriz_a31_d['filas']), 1)

        user = User.objects.create_user(username='analisis_a30ar_a31', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a30ar-a31.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        self.client.force_login(user)
        for codigo, detalle, titulo_seccion in detalles:
            listar_hojas_mock.return_value = [{'codigo': codigo, 'titulo': codigo}]
            analizar_archivo_mock.return_value = detalle
            response = self.client.get(reverse('rem_analisis'), {
                'archivo': archivo.id, 'hoja': codigo, 'seccion': titulo_seccion,
            })
            self.assertEqual(response.status_code, 200)
            self.assertContains(response, 'id="remFocusToggle"')
            self.assertContains(response, 'class="filter-group rem-analysis-filter-grid"')
            for filtro in ('archivo', 'hoja', 'seccion', 'tipo-control', 'edad'):
                self.assertContains(response, f'id="rem-filter-{filtro}"')
            self.assertLess(
                response.content.index(b'id="remAnalysisFilters"'),
                response.content.index(b'id="remFocusToggle"'),
            )
            tabla = response.context['detalle']['secciones'][0]['tablas'][0]
            self.assertIn('matriz_tabular', tabla)

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a32_a34_conservan_encabezados_y_jerarquias_en_horizontal(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        hoja_a32 = openpyxl.Workbook().active
        hoja_a32.title = 'A32'
        hoja_a32['A6'] = 'REM-32 Telemedicina'
        seccion_a32 = 'SECCIÓN A: SEGUIMIENTO REMOTO'
        hoja_a32['A8'] = seccion_a32
        hoja_a32['A9'] = 'PROFESIONAL'
        hoja_a32['B9'] = 'TOTAL'
        hoja_a32['C9'] = 'RANGO ETARIO'
        hoja_a32['C10'] = '0 - 4 años'
        hoja_a32['D10'] = '5 - 9 años'
        hoja_a32['C11'] = 'Hombres'
        hoja_a32['D11'] = 'Mujeres'
        hoja_a32['A12'] = 'Médico/a'
        hoja_a32['B12'] = 1
        hoja_a32['C12'] = 1
        hoja_a32['A13'] = 'Enfermera/o'
        hoja_a32['B13'] = 1
        hoja_a32['D13'] = 1
        hoja_a32['A14'] = 0
        hoja_a32['B14'] = 0

        hoja_a33 = openpyxl.Workbook().active
        hoja_a33.title = 'A33'
        hoja_a33['A6'] = 'REM-33 Hospitalización domiciliaria'
        seccion_a33_c = 'SECCION C: EDUCACIÓN A USUARIOS/AS'
        seccion_a33_d = 'SECCION D: CAPACITACIONES DE EQUIPOS'
        hoja_a33['A8'] = seccion_a33_c
        hoja_a33['A9'] = 'Talleres'
        hoja_a33['B9'] = 'Modalidad'
        hoja_a33['C9'] = 'N° de sesiones'
        hoja_a33['D9'] = 'N° de participantes'
        hoja_a33['B10'] = 'Modalidad remota'
        hoja_a33['B11'] = 'Modalidad presencial'
        hoja_a33['B12'] = 'Total'
        hoja_a33['C12'] = 0
        hoja_a33['D12'] = 0
        hoja_a33['A14'] = seccion_a33_d
        hoja_a33['A15'] = 'CAPACITACIÓN'
        hoja_a33['B15'] = 'PARA NIVEL PRIMARIO'
        hoja_a33['E15'] = 'PARA NIVEL SECUNDARIO'
        hoja_a33['B16'] = 'Modalidad'
        hoja_a33['C16'] = 'N° Sesiones'
        hoja_a33['D16'] = 'N° Participantes'
        hoja_a33['E16'] = 'N° Sesiones'
        hoja_a33['F16'] = 'N° Participantes'
        hoja_a33['A17'] = 'Desde Especialidad'
        hoja_a33['B17'] = 'Modalidad Remota'
        hoja_a33['B18'] = 'Modalidad Presencial'
        hoja_a33['A19'] = 'Desde APS'
        hoja_a33['B19'] = 'Modalidad Remota'
        hoja_a33['B20'] = 'Modalidad Presencial'

        hoja_a34 = openpyxl.Workbook().active
        hoja_a34.title = 'A34'
        hoja_a34['A6'] = 'REM-34 Programa PRAIS'
        seccion_a34_d2 = 'SECCIÓN D.2: INTERVENCIONES GRUPALES'
        seccion_a34_g = 'SECCIÓN G: ACTIVIDADES DE PROMOCIÓN Y PREVENCIÓN'
        hoja_a34['A8'] = seccion_a34_d2
        hoja_a34['A9'] = 'TIPO INTERVENCIÓN'
        hoja_a34['B9'] = 'Profesional'
        hoja_a34['C9'] = 'N° Sesiones'
        hoja_a34['D9'] = 'N° Participantes'
        hoja_a34['E9'] = 'CALIDAD DE ACREDITACIÓN'
        hoja_a34['E10'] = 'Ley 19.123'
        hoja_a34['A11'] = 'Psicoterapia Familiar'
        hoja_a34['B11'] = 'Psicóloga/o'
        hoja_a34['B12'] = 'Psiquiatra'
        hoja_a34['A13'] = 'Psicoterapia Grupal'
        hoja_a34['B13'] = 'Psicóloga/o'
        hoja_a34['A15'] = seccion_a34_g
        hoja_a34['A16'] = 'ACTIVIDADES'
        hoja_a34['B16'] = 'N° Sesiones'
        hoja_a34['C16'] = 'N° Participantes'
        hoja_a34['D16'] = 'RANGO ETARIO Y SEXO'
        hoja_a34['D17'] = 'Menores de 15 años'
        hoja_a34['D18'] = 'Hombres'
        hoja_a34['E18'] = 'Mujeres'
        hoja_a34['A19'] = 'Educación en salud'
        hoja_a34['CI19'] = 0
        hoja_a34['A20'] = 'Operativos de salud preventivo'
        hoja_a34['CI20'] = 0
        hoja_a34['A21'] = 0
        hoja_a34['B21'] = 0

        detalles = [
            ('A32', parsear_hoja_rem(hoja_a32), seccion_a32),
            ('A33', parsear_hoja_rem(hoja_a33), seccion_a33_d),
            ('A34', parsear_hoja_rem(hoja_a34), seccion_a34_d2),
        ]
        tabla_a32 = detalles[0][1]['secciones'][0]['tablas'][0]
        matriz_a32 = _matriz_tabular_rem(tabla_a32)
        self.assertEqual(len(matriz_a32['filas']), 2)
        self.assertEqual(matriz_a32['columnas_etiqueta'], ['PROFESIONAL'])
        self.assertEqual(matriz_a32['filas'][0]['actividad'], 'Médico/a')

        detalle_a33 = detalles[1][1]
        tabla_a33_c = detalle_a33['secciones'][0]['tablas'][0]
        matriz_a33_c = _matriz_tabular_rem(tabla_a33_c)
        self.assertEqual(len(matriz_a33_c['filas']), 3)
        self.assertEqual(
            matriz_a33_c['filas'][0]['categorias_jerarquicas'],
            ['Talleres', 'Modalidad remota'],
        )
        tabla_a33_d = detalle_a33['secciones'][1]['tablas'][0]
        matriz_a33_d = _matriz_tabular_rem(tabla_a33_d)
        self.assertEqual(len(matriz_a33_d['filas']), 4)
        self.assertEqual(
            matriz_a33_d['filas'][0]['categorias_jerarquicas'],
            ['Desde Especialidad', 'Modalidad Remota'],
        )

        detalle_a34 = detalles[2][1]
        tabla_a34_d2 = detalle_a34['secciones'][0]['tablas'][0]
        matriz_a34_d2 = _matriz_tabular_rem(tabla_a34_d2)
        self.assertEqual(len(matriz_a34_d2['filas']), 3)
        self.assertEqual(
            matriz_a34_d2['filas'][0]['categorias_jerarquicas'],
            ['Psicoterapia Familiar', 'Psicóloga/o'],
        )
        tabla_a34_g = detalle_a34['secciones'][1]['tablas'][0]
        matriz_a34_g = _matriz_tabular_rem(tabla_a34_g)
        self.assertEqual(len(matriz_a34_g['filas']), 2)
        self.assertEqual(matriz_a34_g['columnas_etiqueta'], ['ACTIVIDADES'])
        self.assertTrue(all(
            len(fila['valores']) == len(tabla_a34_g['columnas_adicionales'])
            for fila in matriz_a34_g['filas']
        ))

        user = User.objects.create_user(username='analisis_a32_a34', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a32-a34.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        self.client.force_login(user)
        for codigo, detalle, titulo_seccion in detalles:
            listar_hojas_mock.return_value = [{'codigo': codigo, 'titulo': codigo}]
            analizar_archivo_mock.return_value = detalle
            response = self.client.get(reverse('rem_analisis'), {
                'archivo': archivo.id, 'hoja': codigo, 'seccion': titulo_seccion,
            })
            self.assertEqual(response.status_code, 200)
            tabla = response.context['detalle']['secciones'][0]['tablas'][0]
            self.assertIn('matriz_tabular', tabla)

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_a28_a11_muestra_filas_aunque_las_celdas_de_conteo_estan_vacias(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A28'
        hoja['A6'] = 'REM-28 Rehabilitación integral'
        seccion = 'SECCIÓN A.11: ACTIVIDADES Y PARTICIPACIÓN'
        hoja['A8'] = seccion
        hoja['A9'] = 'MODALIDADES DE INTERVENCIÓN'
        hoja['B9'] = 'GRUPO OBJETIVO'
        hoja['C9'] = 'Totales Rehabilitación NNA'
        hoja['E9'] = 'Totales Rehabilitación Integral en APS'
        hoja['C10'] = 'Actividades'
        hoja['D10'] = 'Participantes'
        hoja['E10'] = 'Actividades'
        hoja['F10'] = 'Participantes'
        hoja['A11'] = 'Diagnóstico o planificación participativa'
        hoja['B11'] = 'Comunas, comunidades'
        hoja['B12'] = 'Organizaciones comunitarias'
        hoja['A13'] = 'Actividades de promoción de la salud'
        hoja['B13'] = 'Comunidad educativa'

        detalle = parsear_hoja_rem(hoja)
        tabla = detalle['secciones'][0]['tablas'][0]
        matriz = _matriz_tabular_rem(tabla)

        user = User.objects.create_user(username='analisis_a28_a11', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a28-a11-vacio.xlsm',
            nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        listar_hojas_mock.return_value = [{'codigo': 'A28', 'titulo': 'REM-28 Rehabilitación'}]
        analizar_archivo_mock.return_value = detalle
        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A28', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertEqual(len(matriz['filas']), 3)
        self.assertEqual(matriz['filas'][0]['etiquetas'][0]['rowspan'], 2)
        self.assertTrue(all(not value for value in matriz['filas'][0]['valores']))
        self.assertContains(response, 'Diagnóstico o planificación participativa')
        self.assertContains(response, 'Organizaciones comunitarias')
        self.assertNotContains(response, 'No se detectaron tablas con columnas numéricas')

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
                'condicion': 'Controles Salud Mental',
                'mostrar_condicion': True,
                'condicion_rowspan': 1,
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
    def test_analisis_a07_muestra_seccion_e_con_datos_de_planilla(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a07_e', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a07-e.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A07'
        seccion = 'SECCIÓN E: ACTIVIDADES DE PROFESIONAL DE ENLACE SEGÚN RIESGO'
        hoja['A6'] = 'REM-07 Atención de Especialidades'
        hoja['A10'] = seccion
        hoja['A11'] = 'Profesional de Enlace'
        hoja['C11'] = 'TOTAL'
        hoja['F12'] = '15 - 17 años'
        hoja['C13'] = 'Ambos Sexos'
        hoja['A14'] = 'Ingreso a Atención de PDE'
        hoja['B14'] = 'Riesgo Alto (G3)'
        hoja['C14'] = 17
        hoja['F14'] = 8
        hoja['AJ14'] = 6
        hoja['B15'] = 'Riesgo Moderado (G2)'
        hoja['C15'] = 3
        hoja['A16'] = 'SECCIÓN F: OTRAS ACTIVIDADES'
        listar_hojas_mock.return_value = [{'codigo': 'A07', 'titulo': 'REM-07'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A07', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Ingreso a Atención de PDE', count=1)
        self.assertContains(response, 'Riesgo Alto (G3)')
        self.assertContains(response, 'Riesgo Moderado (G2)')
        self.assertContains(response, 'Procedencia de la derivación')
        self.assertContains(response, '>17</td>')
        self.assertContains(response, '>8</td>')
        self.assertContains(response, '>6</td>')
        self.assertNotContains(response, 'No se detectaron tablas con columnas numéricas Total')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a07_muestra_seccion_f_con_datos_de_planilla(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a07_f', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a07-f.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A07'
        seccion = 'SECCIÓN F: ACTIVIDADES COMITÉ DE PROTECCIÓN DE INFANCIA Y ADOLESCENCIA (CPIA)'
        hoja['A6'] = 'REM-07 Atención de Especialidades'
        hoja['A10'] = seccion
        hoja['A11'] = 'TIPO ACTIVIDAD'
        hoja['C11'] = 'TOTAL'
        hoja['F12'] = '0 - 4 años'
        hoja['C13'] = 'Ambos Sexos'
        hoja['A14'] = 'Análisis de casos'
        hoja['B14'] = 'Sospecha de Maltrato Infantil'
        hoja['C14'] = 20
        hoja['F14'] = 8
        hoja['T14'] = 4
        hoja['V14'] = 3
        hoja['A16'] = 'SECCIÓN G: OTRA ACTIVIDAD'
        listar_hojas_mock.return_value = [{'codigo': 'A07', 'titulo': 'REM-07'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A07', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Análisis de casos')
        self.assertContains(response, 'Sospecha de Maltrato Infantil')
        self.assertContains(response, 'N.º sesiones')
        self.assertContains(response, '>20</td>')
        self.assertContains(response, '>8</td>')
        self.assertContains(response, '>4</td>')
        self.assertNotContains(response, 'No se detectaron tablas con columnas numéricas Total')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a07_muestra_seccion_h_con_datos_de_planilla(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a07_h', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a07-h.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A07'
        seccion = 'SECCIÓN H: TERAPIA HORMONAL GÉNERO AFIRMATIVA (THGA)'
        hoja['A6'] = 'REM-07 Atención de Especialidades'
        hoja['A10'] = seccion
        hoja['A11'] = 'Actividad'
        hoja['B11'] = 'TOTAL'
        hoja['C11'] = 'RANGO ETARIO Y SEXO'
        hoja['K11'] = 'IDENTIDAD DE GÉNERO'
        hoja['C12'] = '18 - 19 años'
        hoja['E12'] = '20 - 24 años'
        hoja['G12'] = '25 - 29 años'
        hoja['I12'] = '30 años o más'
        hoja['A14'] = 'N.º de personas en atención'
        hoja['B14'] = 25
        hoja['C14'] = 3
        hoja['D14'] = 4
        hoja['E14'] = 5
        hoja['F14'] = 6
        hoja['G14'] = 2
        hoja['H14'] = 3
        hoja['I14'] = 1
        hoja['J14'] = 1
        hoja['K14'] = 7
        hoja['L14'] = 8
        hoja['M14'] = 9
        listar_hojas_mock.return_value = [{'codigo': 'A07', 'titulo': 'REM-07'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A07', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'N.º de personas en atención')
        self.assertContains(response, 'Rango etario y sexo')
        self.assertContains(response, 'Identidad de género')
        self.assertContains(response, '>25</td>')
        self.assertContains(response, '>7</td>')
        self.assertContains(response, '>9</td>')
        self.assertNotContains(response, 'No se detectaron tablas con columnas numéricas Total')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a07_muestra_seccion_g_con_datos_de_planilla(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a07_g', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a07-g.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A07'
        seccion = 'SECCIÓN G: ACTIVIDADES COMITÉ ONCOLÓGICO'
        hoja['A6'] = 'REM-07 Atención de Especialidades'
        hoja['A10'] = seccion
        hoja['A11'] = 'TIPO ACTIVIDAD'
        hoja['C11'] = 'Total'
        hoja['F11'] = 'Menor de 18 años'
        hoja['H11'] = '18 años y más'
        hoja['A14'] = 'Casos confirmados presentados a comité'
        hoja['C14'] = 12
        hoja['D14'] = 5
        hoja['E14'] = 7
        hoja['F14'] = 2
        hoja['G14'] = 3
        hoja['H14'] = 3
        hoja['I14'] = 4
        hoja['A15'] = 'Casos totales presentados a comité'
        hoja['C15'] = 20
        listar_hojas_mock.return_value = [{'codigo': 'A07', 'titulo': 'REM-07'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A07', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Casos confirmados presentados a comité')
        self.assertContains(response, 'Menor de 18 años')
        self.assertContains(response, '18 años y más')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>5</td>')
        self.assertContains(response, '>4</td>')
        self.assertNotContains(response, 'No se detectaron tablas con columnas numéricas Total')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_d_con_anidaciones(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_d', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-d.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN D: PACIENTES CON INDICACIÓN DE HOSPITALIZACIÓN'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A102'] = seccion
        hoja['A103'] = 'TIPO DE PACIENTES'
        hoja['C103'] = 'TOTAL'
        hoja['F103'] = 'RANGO ETARIO'
        hoja['C105'] = 'Ambos Sexos'
        hoja['D105'] = 'Hombres'
        hoja['E105'] = 'Mujeres'
        hoja['F104'] = '0 - 4 años'
        hoja['A106'] = 'Total de pacientes con indicación de hospitalización'
        hoja['C106'] = 30
        hoja['D106'] = 12
        hoja['E106'] = 18
        hoja['F106'] = 2
        hoja['G106'] = 3
        hoja['A107'] = 'Pacientes que ingresan a cama hospitalaria'
        hoja['B107'] = 'Menos de 12 Horas'
        hoja['C107'] = 10
        hoja['D107'] = 4
        hoja['E107'] = 6
        hoja['F107'] = 1
        hoja['G107'] = 2
        hoja['B108'] = '12 - 24 Horas'
        hoja['C108'] = 8
        hoja['D108'] = 3
        hoja['E108'] = 5
        hoja['B109'] = 'Mayor a 24 Horas'
        hoja['C109'] = 7
        hoja['D109'] = 2
        hoja['E109'] = 5
        hoja['A110'] = 'Pacientes que rechazan hospitalización'
        hoja['C110'] = 5
        hoja['D110'] = 2
        hoja['E110'] = 3
        hoja['F110'] = 1
        hoja['G110'] = 4
        hoja['AN106'] = 11
        hoja['AO106'] = 9
        hoja['AN107'] = 6
        hoja['AO107'] = 3
        hoja['AN110'] = 2
        hoja['AO110'] = 1
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Pacientes en espera de hospitalización')
        self.assertContains(response, 'Total de pacientes')
        self.assertContains(response, 'Menos de 12 Horas')
        self.assertContains(response, '12 - 24 Horas')
        self.assertContains(response, 'Mayor a 24 Horas')
        self.assertContains(response, 'Pacientes que rechazan hospitalización')
        self.assertContains(response, '>30</td>')
        self.assertContains(response, '>2</td>')
        self.assertContains(response, '>3</td>')
        self.assertContains(response, '>1</td>')
        self.assertContains(response, '>4</td>')
        self.assertContains(response, 'Beneficiarios')
        self.assertContains(response, 'Hospitalización domiciliaria')
        self.assertContains(response, '>11</td>')
        self.assertContains(response, '>9</td>')
        self.assertContains(response, 'rowspan="3"')
        self.assertContains(response, '>10</td>')
        self.assertContains(response, '>4</td>')
        self.assertContains(response, '>6</td>')
        self.assertContains(response, '>8</td>')
        self.assertContains(response, '>3</td>')
        self.assertContains(response, '>5</td>')
        self.assertContains(response, '>7</td>')
        self.assertContains(response, '>2</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_e_con_tiempos_anidados(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_e', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-e.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN E: PACIENTES CON INDICACIÓN DE OBSERVACIÓN EN SAR Y SAPU'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A114'] = seccion
        hoja['A115'] = 'PACIENTES CON INDICACIÓN DE OBSERVACIÓN'
        hoja['D115'] = 'TOTAL'
        hoja['A116'] = 'Pacientes que permanecen en observación'
        hoja['C116'] = 'Menos de 2 Horas'
        hoja['D116'] = 10
        hoja['C117'] = '2 a 6 Horas'
        hoja['D117'] = 8
        hoja['C118'] = 'Mayor a 6 Horas'
        hoja['D118'] = 7
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Pacientes con indicación de observación')
        self.assertContains(response, 'Menos de 2 Horas')
        self.assertContains(response, '2 a 6 Horas')
        self.assertContains(response, 'Mayor a 6 Horas')
        self.assertContains(response, 'rowspan="3"')
        self.assertContains(response, '>10</td>')
        self.assertContains(response, '>8</td>')
        self.assertContains(response, '>7</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_p_segun_documento(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_p', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-p.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN P: ATENCIONES MÉDICAS POR VIOLENCIA SEXUAL'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A197'] = seccion
        hoja['A198'] = 'TIPO DE ATENCIÓN'
        hoja['B198'] = 'TOTAL'
        hoja['C198'] = 'De Turno'
        hoja['D198'] = 'De llamada'
        hoja['A199'] = 'Atención por médico perito'
        hoja['B199'] = 12
        hoja['C199'] = 7
        hoja['D199'] = 5
        hoja['A200'] = 'Atención otros médicos'
        hoja['B200'] = 8
        hoja['C200'] = 3
        hoja['D200'] = 5
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Atenciones médicas por violencia sexual')
        self.assertContains(response, 'Atención por médico perito')
        self.assertContains(response, 'Atención otros médicos')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>7</td>')
        self.assertContains(response, '>5</td>')
        self.assertContains(response, '>8</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_n_con_rangos_y_sexo(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_n', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-n.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN N: CLASIFICACIÓN DE LAS INTERVENCIONES'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A184'] = seccion
        hoja['A185'] = 'CAUSAS DE LA INTERVENCIÓN'
        hoja['B185'] = 'TOTALES'
        hoja['E185'] = 'RANGO ETARIO'
        hoja['B187'] = 'Ambos Sexos'
        hoja['C187'] = 'Hombres'
        hoja['D187'] = 'Mujeres'
        hoja['E187'] = 'Hombres'
        hoja['F187'] = 'Mujeres'
        hoja['A188'] = 'Síndrome Coronario Agudo'
        hoja['B188'] = 20
        hoja['C188'] = 12
        hoja['D188'] = 8
        hoja['E188'] = 3
        hoja['F188'] = 2
        hoja['G188'] = 4
        hoja['H188'] = 3
        hoja['A189'] = 'Paro Cardiorrespiratorio'
        hoja['B189'] = 10
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Clasificación por grandes grupos de diagnósticos')
        self.assertContains(response, 'Síndrome Coronario Agudo')
        self.assertContains(response, '0 - 4 años')
        self.assertContains(response, '>20</td>')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>8</td>')
        self.assertContains(response, '>3</td>')
        self.assertContains(response, '>2</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_m_con_traslados_anidados(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_m', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-m.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN M: TRASLADO SECUNDARIO'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A175'] = seccion
        hoja['A176'] = 'TIPO DE ACCIÓN'
        hoja['C176'] = 'TOTAL DE TRASLADOS'
        hoja['F176'] = 'Beneficiarios'
        hoja['G176'] = 'Por compra de servicios'
        hoja['H176'] = 'Otros'
        hoja['C177'] = 'Ambos'
        hoja['D177'] = 'SAMU'
        hoja['E177'] = 'NO SAMU'
        hoja['A178'] = 'Crítico'
        hoja['B178'] = 'Aéreo'
        hoja['C178'] = 12
        hoja['D178'] = 7
        hoja['E178'] = 5
        hoja['F178'] = 9
        hoja['G178'] = 2
        hoja['H178'] = 1
        hoja['B179'] = 'Terrestre'
        hoja['C179'] = 8
        hoja['B180'] = 'Marítimo'
        hoja['C180'] = 4
        hoja['A181'] = 'No Crítico'
        hoja['B181'] = 'Aéreo'
        hoja['C181'] = 6
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Traslado secundario')
        self.assertContains(response, 'Crítico')
        self.assertContains(response, 'No Crítico')
        self.assertContains(response, 'Aéreo')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>7</td>')
        self.assertContains(response, '>5</td>')
        self.assertContains(response, '>9</td>')
        self.assertContains(response, 'rowspan="3"')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_l_con_grupos_anidados(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_l', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-l.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN L: TRASLADOS PRIMARIOS'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A167'] = seccion
        hoja['A168'] = 'TIPO'
        hoja['C168'] = 'Total'
        hoja['D168'] = 'Beneficiarios'
        hoja['E168'] = 'Por compra de servicios'
        hoja['F168'] = 'Otros'
        hoja['A169'] = 'SAMU'
        hoja['B169'] = 'Básico'
        hoja['C169'] = 10
        hoja['D169'] = 8
        hoja['E169'] = 2
        hoja['F169'] = 0
        hoja['B170'] = 'Avanzado'
        hoja['C170'] = 15
        hoja['A171'] = 'Enrutado'
        hoja['B171'] = 'Básico'
        hoja['C171'] = 5
        hoja['A172'] = 'No SAMU'
        hoja['B172'] = 'Terrestre'
        hoja['C172'] = 7
        hoja['B173'] = 'Marítimo'
        hoja['C173'] = 3
        hoja['B174'] = 'Aéreo'
        hoja['C174'] = 4
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Traslados primarios')
        self.assertContains(response, 'SAMU')
        self.assertContains(response, 'Avanzado')
        self.assertContains(response, 'No SAMU')
        self.assertContains(response, 'Por compra de servicios')
        self.assertContains(response, '>10</td>')
        self.assertContains(response, '>8</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_k_con_tiempos_y_atributos(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_k', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-k.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN K: INTERVENCIONES PRE HOSPITALARIAS (SAMU)'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A162'] = seccion
        hoja['A163'] = 'TIPO DE ACCIÓN'
        hoja['C163'] = 'N.º INTERVENCIONES'
        hoja['F163'] = 'Beneficiarios'
        hoja['G163'] = 'Tiempo críticas'
        hoja['J163'] = 'Tiempo no críticas'
        hoja['M163'] = 'Atributos críticas'
        hoja['A165'] = 'Intervenciones Clínicas Pre Hospitalarias'
        hoja['B165'] = 'Intervención de Móvil Básico'
        hoja['C165'] = 20
        hoja['D165'] = 12
        hoja['E165'] = 8
        hoja['F165'] = 18
        hoja['G165'] = 5
        hoja['H165'] = 4
        hoja['I165'] = 3
        hoja['J165'] = 4
        hoja['K165'] = 3
        hoja['L165'] = 1
        hoja['M165'] = 6
        hoja['N165'] = 4
        hoja['O165'] = 2
        hoja['B166'] = 'Intervención de Móvil Avanzado'
        hoja['C166'] = 15
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Intervenciones pre hospitalarias')
        self.assertContains(response, 'Intervención de Móvil Básico')
        self.assertContains(response, 'Intervención de Móvil Avanzado')
        self.assertContains(response, 'Tiempo de llegada - críticas')
        self.assertContains(response, 'Atributos de intervención crítica')
        self.assertContains(response, '>20</td>')
        self.assertContains(response, '>18</td>')
        self.assertContains(response, '>6</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_j_con_llamadas(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_j', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-j.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN J: LLAMADOS DE URGENCIA'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A159'] = seccion
        hoja['A160'] = 'TIPO DE ACCIÓN'
        hoja['C160'] = 'Total de Llamadas'
        hoja['D160'] = 'Llamadas Válidas'
        hoja['A161'] = 'Centro Regulador, Centro de Despacho o Centro Coordinador'
        hoja['B161'] = 'N.º llamados de urgencia'
        hoja['C161'] = 25
        hoja['D161'] = 20
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Llamados de urgencia')
        self.assertContains(response, 'N.º llamados de urgencia')
        self.assertContains(response, 'Total de llamadas')
        self.assertContains(response, 'Llamadas válidas')
        self.assertContains(response, '>25</td>')
        self.assertContains(response, '>20</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_i_con_patologias_y_total(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_i', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-i.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN I: MOTIVOS DE ATENCIÓN POR EMERGENCIA OBSTÉTRICA'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A143'] = seccion
        hoja['A144'] = 'PATOLOGÍA'
        hoja['B144'] = 'Cantidad'
        hoja['A146'] = 'Preeclampsia Severa'
        hoja['B146'] = 12
        hoja['A147'] = 'Eclampsia'
        hoja['B147'] = 4
        hoja['A158'] = 'TOTAL'
        hoja['B158'] = 16
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Motivos de atención por emergencia obstétrica')
        self.assertContains(response, 'Preeclampsia Severa')
        self.assertContains(response, 'Eclampsia')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>4</td>')
        self.assertContains(response, '>16</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_h_con_beneficiarios(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_h', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-h.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN H: ATENCIONES POR ANTICONCEPCIÓN DE EMERGENCIA'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A138'] = seccion
        hoja['A139'] = 'CONCEPTO'
        hoja['C139'] = 'TOTAL'
        hoja['D139'] = 'RANGO ETARIO'
        hoja['J139'] = 'Beneficiarios'
        hoja['D140'] = '10 - 14 años'
        hoja['E140'] = '15 - 19 años'
        hoja['F140'] = '20 - 24 años'
        hoja['G140'] = '25 - 34 años'
        hoja['H140'] = '35 - 44 años'
        hoja['I140'] = '45 - 54 años'
        hoja['A141'] = 'Atención por Anticoncepción de Emergencia'
        hoja['B141'] = 'Con entrega de Anticonceptivo'
        hoja['C141'] = 12
        hoja['D141'] = 1
        hoja['E141'] = 2
        hoja['F141'] = 3
        hoja['G141'] = 4
        hoja['H141'] = 1
        hoja['I141'] = 1
        hoja['J141'] = 9
        hoja['B142'] = 'Sin entrega de Anticonceptivo'
        hoja['C142'] = 8
        hoja['J142'] = 6
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Atenciones por anticoncepción de emergencia')
        self.assertContains(response, 'Con entrega de Anticonceptivo')
        self.assertContains(response, 'Sin entrega de Anticonceptivo')
        self.assertContains(response, 'Beneficiarios')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>9</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_g1_con_agresor(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_g1', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-g1.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN G.1: CARACTERIZACIÓN DEL AGRESOR'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A132'] = seccion
        hoja['A133'] = 'CONCEPTO'
        hoja['B133'] = 'AGRESOR/A'
        hoja['F133'] = 'Total'
        hoja['B134'] = 'Pareja/ Ex pareja'
        hoja['C134'] = 'Familiar'
        hoja['D134'] = 'Conocido/a'
        hoja['E134'] = 'Desconocido/a'
        hoja['F134'] = 'Hombre'
        hoja['G134'] = 'Mujer'
        hoja['A135'] = 'Violencia Intrafamiliar'
        hoja['B135'] = 4
        hoja['C135'] = 3
        hoja['D135'] = 2
        hoja['E135'] = 1
        hoja['F135'] = 6
        hoja['G135'] = 4
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Caracterización del agresor')
        self.assertContains(response, 'Violencia Intrafamiliar')
        self.assertContains(response, 'Pareja / Ex pareja')
        self.assertContains(response, '>4</td>')
        self.assertContains(response, '>6</td>')
        self.assertContains(response, '>4</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_c_con_tabla_del_documento(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_c', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-c.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN C: ATENCIONES REALIZADAS POR MÉDICOS Y ODONTÓLOGOS ESPECIALISTAS'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A79'] = seccion
        hoja['A80'] = 'ESPECIALIDADES'
        hoja['B80'] = 'TOTAL'
        hoja['C80'] = 'De turno'
        hoja['D80'] = 'Consultor de llamada'
        hoja['E80'] = 'Otros'
        hoja['A81'] = 'Medicina Interna'
        hoja['B81'] = 12
        hoja['C81'] = 5
        hoja['D81'] = 4
        hoja['E81'] = 3
        hoja['A101'] = 'TOTAL'
        hoja['B101'] = 12
        hoja['C101'] = 5
        hoja['D101'] = 4
        hoja['E101'] = 3
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Atenciones por especialidad')
        self.assertContains(response, 'Medicina Interna')
        self.assertContains(response, 'Consultor de llamada')
        self.assertContains(response, '>12</td>')
        self.assertContains(response, '>5</td>')
        self.assertContains(response, '>TOTAL</td>')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_analisis_a08_muestra_seccion_a3_con_tabla_del_documento(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a08_a3', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a08-a3.xlsm',
            nombre_original='Serie A.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        libro = openpyxl.Workbook()
        hoja = libro.active
        hoja.title = 'A08'
        seccion = 'SECCIÓN A.3: ATENCIONES DE URGENCIA REALIZADAS EN ESTABLECIMIENTOS DE BAJA COMPLEJIDAD'
        hoja['A6'] = 'REM-A08 Atención de Urgencia'
        hoja['A27'] = seccion
        hoja['A28'] = 'PROFESIONAL'
        hoja['B28'] = 'TOTAL'
        hoja['E28'] = 'RANGO ETARIO Y SEXO'
        hoja['AM28'] = 'Beneficiarios'
        hoja['AN28'] = 'Demanda de Urgencia'
        hoja['E29'] = '0 - 4'
        hoja['G29'] = '5 - 9'
        hoja['A31'] = 'Médico'
        hoja['B31'] = 25
        hoja['C31'] = 10
        hoja['D31'] = 15
        hoja['E31'] = 3
        hoja['F31'] = 4
        hoja['G31'] = 5
        hoja['H31'] = 6
        hoja['AL31'] = 2
        hoja['AM31'] = 7
        hoja['AN31'] = 18
        listar_hojas_mock.return_value = [{'codigo': 'A08', 'titulo': 'REM-A08'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A08', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'Atenciones por profesional')
        self.assertContains(response, 'Médico')
        self.assertContains(response, 'Rango etario y sexo')
        self.assertContains(response, 'Beneficiarios')
        self.assertContains(response, 'Demanda de Urgencia')
        self.assertContains(response, '>25</td>')
        self.assertContains(response, '>7</td>')
        self.assertContains(response, '>18</td>')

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
    def test_analisis_a11_seccion_f_agrupa_instancia_con_subcategorias(
        self, analizar_archivo_mock, listar_hojas_mock, _storage_exists_mock,
    ):
        user = User.objects.create_user(username='analisis_a11_f', password='password123')
        user.perfil.rol = 'DIRECTORA'
        user.perfil.save()
        archivo = ArchivoREM.objects.create(
            archivo='rem_uploads/test-a11-f.xlsm', nombre_original='6 - Serie A junio.xlsm',
            ano=2026, mes=6, serie='REM Serie A',
        )
        workbook = openpyxl.Workbook()
        hoja = workbook.active
        hoja.title = 'A11'
        hoja['A6'] = 'REM-A11. EXÁMENES DE PESQUISA DE ENFERMEDADES TRASMISIBLES'
        seccion = 'SECCIÓN F: EXÁMENES DE VIH POR TECNICA VISUAL/RAPIDA Y GRUPOS DE USUARIOS'
        hoja['A10'] = seccion
        hoja['A11'] = 'GRUPOS DE USUARIOS POR INSTANCIA'
        hoja['C11'] = 'TOTAL'
        hoja['E11'] = 'RANGO ETARIO'
        hoja['G11'] = 'POR SEXO'
        hoja['K11'] = 'Pueblos originarios'
        hoja['E12'] = '15 - 19 años'
        hoja['G12'] = 'Hombres'
        hoja['I12'] = 'Mujeres'
        for col, par in ((3, 'TOTAL'), (5, '15-19'), (7, 'H'), (9, 'M'), (11, 'PO')):
            hoja.cell(13, col, 'Procesados')
            hoja.cell(13, col + 1, 'Confirmados positivos por ISP')
        hoja['A14'] = 'Interior establecimiento salud (intramuro)'
        hoja['B14'] = 'Gestantes primer examen'
        hoja['C14'] = 0
        hoja['D14'] = 0
        hoja['B15'] = 'Por consulta espontánea'
        hoja['C15'] = 2
        hoja['D15'] = 0
        hoja['E15'] = 1
        hoja['G15'] = 2
        hoja['A16'] = 'Exterior establecimiento de salud (extramuro)'
        hoja['B16'] = 'Centros penitenciarios'
        hoja['C16'] = 0
        hoja['D16'] = 0

        listar_hojas_mock.return_value = [{'codigo': 'A11', 'titulo': 'REM-A11 Exámenes'}]
        analizar_archivo_mock.return_value = parsear_hoja_rem(hoja)

        self.client.force_login(user)
        response = self.client.get(reverse('rem_analisis'), {
            'archivo': archivo.id, 'hoja': 'A11', 'seccion': seccion,
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'GRUPOS DE USUARIOS POR INSTANCIA')
        self.assertContains(response, 'Confirmados positivos por ISP')
        self.assertContains(response, '<td rowspan="2"', html=False)
        self.assertContains(response, 'Interior establecimiento salud (intramuro)')
        self.assertContains(response, 'Gestantes primer examen')
        self.assertContains(response, 'Por consulta espontánea')
        self.assertContains(response, '<td rowspan="1"', html=False)
        self.assertContains(response, 'Exterior establecimiento de salud (extramuro)')
        self.assertContains(response, 'Centros penitenciarios')
        self.assertContains(response, '>2</td>')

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
        cache.clear()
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
        ArchivoREM.objects.create(
            archivo='rem_uploads/test-enero.xlsx',
            nombre_original='REM enero.xlsx',
            ano=2026,
            mes=1,
        )

        response = self.client.get(reverse('dashboard'), {
            'ano': 2026,
            'mes': 2,
            'hoja': 'A01',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, 'id="chartLineaStatus"')
        self.assertContains(
            response,
            f'data-url="{reverse("dashboard_tendencia")}"',
        )
        self.assertEqual(analizar_archivo_mock.call_count, 1)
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
    def test_tendencia_dashboard_se_calcula_una_vez_y_se_reutiliza(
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
        parametros = {'ano': 2026, 'hoja': 'A01'}

        primera_respuesta = self.client.get(reverse('dashboard_tendencia'), parametros)
        segunda_respuesta = self.client.get(reverse('dashboard_tendencia'), parametros)

        self.assertEqual(primera_respuesta.status_code, 200)
        self.assertEqual(primera_respuesta.json()['tendencia_valores'][1], 90)
        self.assertEqual(segunda_respuesta.status_code, 200)
        self.assertEqual(segunda_respuesta.json(), primera_respuesta.json())
        self.assertEqual(analizar_archivo_mock.call_count, 1)
        self.assertEqual(listar_hojas_mock.call_count, 1)

        MetaMensualProgresionREM.objects.filter(
            mes=2,
            tipo_control='Control cumplido',
        ).update(valor_meta=20)
        tercera_respuesta = self.client.get(reverse('dashboard_tendencia'), parametros)

        self.assertEqual(tercera_respuesta.json()['tendencia_valores'][1], 73.3)
        self.assertEqual(analizar_archivo_mock.call_count, 2)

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
        self.assertContains(response, 'Guardar todas las metas ingresadas')
        self.assertContains(response, 'Guardar meta mensual')
        self.assertContains(response, 'Guardar meta anual')
        self.assertContains(response, 'Avance mensual')
        self.assertContains(response, 'id="chart-0"')
        self.assertContains(response, 'width: 66.67%;')
        self.assertContains(response, '67% de avance')
        self.assertContains(response, 'Realizado: 12 de 18 (meta del mes)')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_calcula_avance_anual_sumando_los_meses_cargados(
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
        MetaProgresionREM.objects.create(
            ano=2026,
            hoja='A01',
            seccion='SECCIÓN A: Controles de salud',
            tipo_control='Control cardiovascular',
            valor_meta=44,
        )

        response = self.client.get(reverse('rem_progresion'), {
            'archivo': self.archivo_febrero.id,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
            'tipo_control': 'Control cardiovascular',
            'ano_anual': 2026,
        })

        self.assertEqual(response.status_code, 200)
        progresion = response.context['progresiones'][0]
        self.assertEqual(progresion['total_anual'], Decimal('22'))
        self.assertEqual(progresion['meta_anual'], Decimal('44'))
        self.assertEqual(progresion['porcentaje_anual'], 50)
        self.assertEqual(progresion['ancho_avance_anual'], 50)
        self.assertContains(response, 'rem-progress-fill-annual')
        self.assertContains(response, 'width: 50.00%;')
        self.assertContains(response, 'Avance anual · 2026')

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_guarda_meta_anual_independiente_de_la_mensual(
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
            'ano_anual': 2026,
            'hoja': 'A01',
            'seccion': 'SECCIÓN A: Controles de salud',
            'tipo_control': 'Control cardiovascular',
            'meta_seccion': 'SECCIÓN A: Controles de salud',
            'meta_tipo_control': 'Control cardiovascular',
            'tipo_meta': 'anual',
            'valor_meta_anual': '120',
        })

        self.assertEqual(response.status_code, 302)
        meta = MetaProgresionREM.objects.get(
            ano=2026,
            hoja='A01',
            seccion='SECCIÓN A: Controles de salud',
            tipo_control='Control cardiovascular',
        )
        self.assertEqual(meta.valor_meta, Decimal('120'))
        self.assertFalse(MetaMensualProgresionREM.objects.exists())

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

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_guardado_general_asigna_cada_meta_a_su_control_y_periodo(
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
            'ano_anual': 2026,
            'hoja': 'A01',
            'guardar_general': '1',
            'valor_meta_mensual_0': '101',
            'valor_meta_mensual_1': '202',
            'valor_meta_anual_0': '303',
        })

        self.assertEqual(response.status_code, 302)
        metas_mensuales = {
            meta.tipo_control: meta.valor_meta
            for meta in MetaMensualProgresionREM.objects.all()
        }
        self.assertEqual(metas_mensuales, {
            'Control cardiovascular': Decimal('101'),
            'Control infantil': Decimal('202'),
        })
        metas_anuales = {
            meta.tipo_control: meta.valor_meta
            for meta in MetaProgresionREM.objects.all()
        }
        self.assertEqual(metas_anuales, {
            'Control cardiovascular': Decimal('303'),
        })

    @patch('django.core.files.storage.FileSystemStorage.exists', return_value=True)
    @patch('reportes.views.listar_hojas_archivo')
    @patch('reportes.views.analizar_archivo')
    def test_guardado_individual_no_guarda_los_otros_campos_del_formulario(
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
            'ano_anual': 2026,
            'hoja': 'A01',
            'guardar_individual': 'anual_1',
            'valor_meta_anual_1': '501',
            'valor_meta_mensual_0': '888',
        })

        self.assertEqual(response.status_code, 302)
        meta = MetaProgresionREM.objects.get()
        self.assertEqual(meta.tipo_control, 'Control infantil')
        self.assertEqual(meta.valor_meta, Decimal('501'))
        self.assertFalse(MetaMensualProgresionREM.objects.exists())
