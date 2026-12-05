from django.db import models
from django.contrib.auth.models import User

class PerfilUsuario(models.Model):
    ROL_CHOICES = [
        ('GESTOR_INFORMACION', 'Gestor de Información (Administrador)'),
        ('SUBDIRECCION', 'Subdirección (Clínica y Administrativa)'),
        ('DIRECTORA', 'Directora'),
        ('JEFE_PROGRAMA', 'Jefe de Programa'),
    ]

    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='perfil')
    rol = models.CharField(max_length=30, choices=ROL_CHOICES, default='JEFE_PROGRAMA')
    rut = models.CharField(max_length=15, blank=True, verbose_name="RUT")
    telefono = models.CharField(max_length=20, blank=True, verbose_name="Teléfono")
    intentos_fallidos_login = models.PositiveSmallIntegerField(
        default=0,
        verbose_name="Intentos fallidos de inicio de sesión",
    )
    acceso_bloqueado = models.BooleanField(
        default=False,
        verbose_name="Acceso bloqueado",
    )
    
    # Para Jefes de Programa:
    programa_asignado = models.ForeignKey(
        'metas.ProgramaSalud',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='jefes_asignados',
        verbose_name="Programa Asignado"
    )

    creado_el = models.DateTimeField(auto_now_add=True)
    actualizado_el = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Perfil de Usuario"
        verbose_name_plural = "Perfiles de Usuario"

    def __str__(self):
        return f"{self.user.get_full_name() or self.user.username} ({self.get_rol_display()})"

    @property
    def es_admin(self):
        return self.rol == 'GESTOR_INFORMACION' or self.user.is_superuser

    @property
    def es_subdireccion(self):
        return self.rol == 'SUBDIRECCION'

    @property
    def es_directora(self):
        return self.rol == 'DIRECTORA'

    @property
    def es_jefe_programa(self):
        return self.rol == 'JEFE_PROGRAMA'

    def puede_cargar_rem(self):
        return self.rol in ['GESTOR_INFORMACION', 'SUBDIRECCION'] or self.user.is_superuser

    def puede_parametrizar(self):
        return self.rol in ['GESTOR_INFORMACION', 'SUBDIRECCION'] or self.user.is_superuser

    def puede_exportar(self):
        return True  # Todos pueden exportar los datos a los que tienen acceso según RF-09

    def puede_gestionar_usuarios(self):
        return self.rol == 'GESTOR_INFORMACION' or self.user.is_superuser

from django.db.models.signals import post_save
from django.dispatch import receiver

@receiver(post_save, sender=User)
def crear_o_actualizar_perfil(sender, instance, created, **kwargs):
    if created:
        rol_default = 'GESTOR_INFORMACION' if instance.is_superuser else 'JEFE_PROGRAMA'
        PerfilUsuario.objects.get_or_create(user=instance, defaults={'rol': rol_default})

