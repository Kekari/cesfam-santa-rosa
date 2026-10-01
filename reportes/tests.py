from django.test import TestCase, Client
from django.contrib.auth.models import User
from django.urls import reverse
from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM
from rem_loader.models import ArchivoREM, RegistroMedicionREM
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
