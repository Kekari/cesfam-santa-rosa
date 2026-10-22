from django.db import models
from django.contrib.auth.models import User
from .middleware import get_current_request

class RegistroAuditoria(models.Model):
    ACCIONES_CHOICES = [
        ('LOGIN', 'Inicio de Sesión'),
        ('LOGOUT', 'Cierre de Sesión'),
        ('CARGA_REM', 'Carga de Archivo REM'),
        ('RECALCULAR_REM', 'Recálculo de Indicadores'),
        ('ELIMINAR_REM', 'Eliminación de Archivo REM'),
        ('CREAR_PARAMETRO', 'Creación de Parámetro / Meta'),
        ('EDITAR_PARAMETRO', 'Edición de Parámetro / Mapeo de Celda'),
        ('ELIMINAR_PARAMETRO', 'Eliminación de Parámetro'),
        ('EXPORTAR_EXCEL', 'Exportación a Excel (XLSX)'),
        ('EXPORTAR_CSV', 'Exportación a CSV'),
        ('GESTION_USUARIOS', 'Gestión de Usuarios'),
    ]

    usuario = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, verbose_name="Usuario")
    nombre_usuario = models.CharField(max_length=150, verbose_name="Nombre de Usuario")
    rol_usuario = models.CharField(max_length=50, blank=True, verbose_name="Rol")
    accion = models.CharField(max_length=40, choices=ACCIONES_CHOICES, verbose_name="Acción")
    modulo = models.CharField(max_length=60, verbose_name="Módulo")
    descripcion = models.TextField(verbose_name="Detalle de la Operación")
    ip_origen = models.GenericIPAddressField(null=True, blank=True, verbose_name="Dirección IP")
    fecha_hora = models.DateTimeField(auto_now_add=True, verbose_name="Fecha y Hora")

    class Meta:
        verbose_name = "Registro de Auditoría"
        verbose_name_plural = "Registros de Auditoría"
        ordering = ['-fecha_hora']

    def __str__(self):
        return f"[{self.fecha_hora.strftime('%d/%m/%Y %H:%M:%S')}] {self.nombre_usuario} - {self.get_accion_display()} ({self.modulo})"

def registrar_evento(accion, modulo, descripcion, request=None, usuario=None):
    """
    Función utilitaria para registrar eventos de auditoría en cualquier parte del sistema.
    """
    if request is None:
        request = get_current_request()

    user = usuario or (request.user if request and request.user.is_authenticated else None)
    
    nombre_usuario = user.username if user else "Sistema / Anónimo"
    rol_str = "Desconocido"
    if user:
        if hasattr(user, 'perfil'):
            rol_str = user.perfil.get_rol_display()
        elif user.is_superuser:
            rol_str = "Superusuario"
            
    ip = None
    if request:
        x_forwarded_for = request.META.get('HTTP_X_FORWARDED_FOR')
        if x_forwarded_for:
            ip = x_forwarded_for.split(',')[0].strip()
        else:
            ip = request.META.get('REMOTE_ADDR')

    return RegistroAuditoria.objects.create(
        usuario=user,
        nombre_usuario=nombre_usuario,
        rol_usuario=rol_str,
        accion=accion,
        modulo=modulo,
        descripcion=descripcion,
        ip_origen=ip
    )
