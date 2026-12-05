from django.test import TestCase
from django.test import override_settings
from django.contrib.auth.models import User
from django.urls import reverse


class BloqueoInicioSesionTests(TestCase):
    def setUp(self):
        self.usuario = User.objects.create_user(
            username='usuario_bloqueo',
            password='clave-segura-123',
        )

    def test_bloquea_despues_de_mas_de_tres_contrasenas_incorrectas(self):
        for intentos in range(1, 5):
            response = self.client.post(reverse('login'), {
                'username': self.usuario.username,
                'password': 'contrasena-incorrecta',
            })

            self.assertEqual(response.status_code, 200)
            self.usuario.perfil.refresh_from_db()
            self.assertEqual(
                self.usuario.perfil.intentos_fallidos_login,
                intentos,
            )
            self.assertEqual(
                self.usuario.perfil.acceso_bloqueado,
                intentos == 4,
            )
            if intentos == 4:
                self.assertContains(
                    response,
                    "Tu cuenta está bloqueada por superar los 3 intentos fallidos.",
                )

        response = self.client.post(reverse('login'), {
            'username': self.usuario.username,
            'password': 'clave-segura-123',
        })

        self.assertEqual(response.status_code, 200)
        self.assertContains(
            response,
            "Contacta al administrador para desbloquearla.",
        )
        self.assertNotIn('_auth_user_id', self.client.session)

    def test_inicio_correcto_reinicia_intentos_fallidos(self):
        for _ in range(3):
            self.client.post(reverse('login'), {
                'username': self.usuario.username,
                'password': 'contrasena-incorrecta',
            })

        response = self.client.post(reverse('login'), {
            'username': self.usuario.username,
            'password': 'clave-segura-123',
        })

        self.assertEqual(response.status_code, 302)
        self.usuario.perfil.refresh_from_db()
        self.assertEqual(self.usuario.perfil.intentos_fallidos_login, 0)
        self.assertFalse(self.usuario.perfil.acceso_bloqueado)

    def test_administrador_puede_desbloquear_usuario(self):
        self.usuario.perfil.acceso_bloqueado = True
        self.usuario.perfil.intentos_fallidos_login = 4
        self.usuario.perfil.save()
        administrador = User.objects.create_user(
            username='administrador_bloqueo',
            password='clave-admin-123',
        )
        administrador.perfil.rol = 'GESTOR_INFORMACION'
        administrador.perfil.save()
        self.client.force_login(administrador)

        response = self.client.post(
            reverse('usuario_desbloquear', args=[self.usuario.id]),
        )

        self.assertRedirects(response, reverse('usuarios_lista'))
        self.usuario.perfil.refresh_from_db()
        self.assertFalse(self.usuario.perfil.acceso_bloqueado)
        self.assertEqual(self.usuario.perfil.intentos_fallidos_login, 0)
        self.client.logout()
        response = self.client.post(reverse('login'), {
            'username': self.usuario.username,
            'password': 'clave-segura-123',
        })
        self.assertEqual(response.status_code, 302)
        self.assertEqual(
            self.client.session['_auth_user_id'],
            str(self.usuario.id),
        )

    def test_usuario_no_administrador_no_puede_desbloquear(self):
        self.usuario.perfil.acceso_bloqueado = True
        self.usuario.perfil.intentos_fallidos_login = 4
        self.usuario.perfil.save()
        usuario_comun = User.objects.create_user(
            username='usuario_comun',
            password='clave-usuario-123',
        )
        usuario_comun.perfil.rol = 'JEFE_PROGRAMA'
        usuario_comun.perfil.save()
        self.client.force_login(usuario_comun)

        response = self.client.post(
            reverse('usuario_desbloquear', args=[self.usuario.id]),
        )

        self.assertRedirects(response, reverse('dashboard'))
        self.usuario.perfil.refresh_from_db()
        self.assertTrue(self.usuario.perfil.acceso_bloqueado)
        self.assertEqual(self.usuario.perfil.intentos_fallidos_login, 4)

    def test_volver_al_login_cierra_la_sesion_y_no_guarda_la_pagina_en_cache(self):
        self.client.force_login(self.usuario)

        response = self.client.get(reverse('login'))

        self.assertEqual(response.status_code, 200)
        self.assertNotIn('_auth_user_id', self.client.session)
        self.assertIn('no-store', response['Cache-Control'])
        self.assertContains(
            response,
            "La sesión se cerró al volver a la pantalla de inicio de sesión.",
        )
        response_siguiente = self.client.get(reverse('dashboard'))
        self.assertRedirects(
            response_siguiente,
            f"{reverse('login')}?next={reverse('dashboard')}",
        )

    def test_respuestas_autenticadas_no_se_guardan_en_cache_del_navegador(self):
        administrador = User.objects.create_user(
            username='administrador_cache',
            password='clave-admin-123',
        )
        administrador.perfil.rol = 'GESTOR_INFORMACION'
        administrador.perfil.save()
        self.client.force_login(administrador)

        response = self.client.get(reverse('usuarios_lista'))

        self.assertEqual(response.status_code, 200)
        self.assertIn('no-store', response['Cache-Control'])


class PaginaError404Tests(TestCase):
    @override_settings(DEBUG=True)
    def test_ruta_inexistente_muestra_404_personalizada_con_debug(self):
        response = self.client.get('/auth/login/asdasd')

        self.assertEqual(response.status_code, 404)
        self.assertContains(response, 'Esta página no existe', status_code=404)
        self.assertContains(
            response,
            f'href="{reverse("login")}"',
            status_code=404,
        )

    @override_settings(DEBUG=False)
    def test_visitante_sin_sesion_ve_404_con_enlace_al_login(self):
        response = self.client.get('/ruta-inexistente/')

        self.assertEqual(response.status_code, 404)
        self.assertContains(response, '404', status_code=404)
        self.assertContains(
            response,
            f'href="{reverse("login")}"',
            status_code=404,
        )

    @override_settings(DEBUG=False)
    def test_usuario_autenticado_puede_volver_a_la_pagina_referida(self):
        usuario = User.objects.create_user(
            username='usuario_404',
            password='clave-usuario-123',
        )
        self.client.force_login(usuario)

        response = self.client.get(
            '/ruta-inexistente/',
            HTTP_REFERER='http://testserver/auth/usuarios/',
        )

        self.assertEqual(response.status_code, 404)
        self.assertContains(
            response,
            'href="http://testserver/auth/usuarios/"',
            status_code=404,
        )

    @override_settings(DEBUG=False)
    def test_no_permite_referer_externo_como_destino(self):
        usuario = User.objects.create_user(
            username='usuario_404_seguro',
            password='clave-usuario-123',
        )
        self.client.force_login(usuario)

        response = self.client.get(
            '/ruta-inexistente/',
            HTTP_REFERER='https://sitio-externo.example/retorno',
        )

        self.assertEqual(response.status_code, 404)
        self.assertContains(
            response,
            f'href="{reverse("dashboard")}"',
            status_code=404,
        )
