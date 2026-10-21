from django.test import TestCase, Client
from django.contrib.auth.models import User
from django.urls import reverse
from decimal import Decimal
from unittest.mock import patch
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


class ProgresionREMTests(TestCase):
    def setUp(self):
        self.client = Client()
        user = User.objects.create_user(username='progresion_test', password='password123')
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
