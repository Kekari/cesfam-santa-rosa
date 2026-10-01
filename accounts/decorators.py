from functools import wraps
from django.shortcuts import redirect
from django.contrib import messages
from django.core.exceptions import PermissionDenied

def rol_requerido(roles_permitidos):
    """
    Decorador para restringir el acceso a vistas según los roles del perfil de usuario.
    """
    def decorator(view_func):
        @wraps(view_func)
        def _wrapped_view(request, *args, **kwargs):
            if not request.user.is_authenticated:
                return redirect('login')
            
            if request.user.is_superuser:
                return view_func(request, *args, **kwargs)

            perfil = getattr(request.user, 'perfil', None)
            if not perfil:
                messages.error(request, "Tu usuario no tiene un perfil configurado.")
                return redirect('login')

            if perfil.rol in roles_permitidos:
                return view_func(request, *args, **kwargs)

            messages.warning(request, "No tienes permisos para acceder a este módulo institucional.")
            return redirect('dashboard')

        return _wrapped_view
    return decorator

def solo_admin(view_func):
    return rol_requerido(['GESTOR_INFORMACION'])(view_func)

def puede_cargar_rem(view_func):
    return rol_requerido(['GESTOR_INFORMACION', 'SUBDIRECCION'])(view_func)

def puede_parametrizar(view_func):
    return rol_requerido(['GESTOR_INFORMACION', 'SUBDIRECCION'])(view_func)
