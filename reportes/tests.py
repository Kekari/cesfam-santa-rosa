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
