from urllib.parse import urlsplit

from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.contrib.auth.models import User
from django.contrib import messages
from django.urls import reverse
from django.utils.http import url_has_allowed_host_and_scheme
from django.views.decorators.cache import never_cache
from django.db import transaction
from django.views.decorators.http import require_POST
from .models import PerfilUsuario
from .forms import LoginForm, UsuarioForm
from .decorators import solo_admin
from auditoria.models import registrar_evento

MAX_INTENTOS_FALLIDOS_LOGIN = 4


def _registrar_intento_fallido(usuario):
    with transaction.atomic():
        perfil, _ = PerfilUsuario.objects.get_or_create(user=usuario)
        perfil = PerfilUsuario.objects.select_for_update().get(pk=perfil.pk)
        if perfil.acceso_bloqueado:
            return True
        perfil.intentos_fallidos_login += 1
        if perfil.intentos_fallidos_login >= MAX_INTENTOS_FALLIDOS_LOGIN:
            perfil.acceso_bloqueado = True
        perfil.save(update_fields=['intentos_fallidos_login', 'acceso_bloqueado'])
        return perfil.acceso_bloqueado


def _restablecer_intentos_fallidos(usuario):
    with transaction.atomic():
        perfil, _ = PerfilUsuario.objects.get_or_create(user=usuario)
        perfil = PerfilUsuario.objects.select_for_update().get(pk=perfil.pk)
        if perfil.acceso_bloqueado:
            return False
        if perfil.intentos_fallidos_login:
            perfil.intentos_fallidos_login = 0
            perfil.save(update_fields=['intentos_fallidos_login'])
        return True


@never_cache
def login_view(request):
    if request.user.is_authenticated:
        logout(request)
        messages.info(request, "La sesión se cerró al volver a la pantalla de inicio de sesión.")

    if request.method == 'POST':
        form = LoginForm(request.POST)
        if form.is_valid():
            username = form.cleaned_data['username']
            password = form.cleaned_data['password']
            user = authenticate(request, username=username, password=password)
            if user is not None:
                if _restablecer_intentos_fallidos(user):
                    login(request, user)
                    # Registrar auditoría
                    registrar_evento(
                        accion='LOGIN',
                        modulo='Autenticación',
                        descripcion=f"Inicio de sesión exitoso del usuario {user.username}.",
                        request=request,
                        usuario=user
                    )
                    messages.success(request, f"¡Bienvenido(a), {user.get_full_name() or user.username}!")
                    next_url = request.GET.get('next', 'dashboard')
                    return redirect(next_url)
                messages.error(
                    request,
                    "Tu cuenta está bloqueada por superar los 3 intentos fallidos. "
                    "Contacta al administrador para desbloquearla.",
                )
            else:
                usuario_existente = User.objects.filter(username=username).first()
                if usuario_existente:
                    bloqueado = _registrar_intento_fallido(usuario_existente)
                else:
                    bloqueado = False
                if bloqueado:
                    messages.error(
                        request,
                        "Tu cuenta está bloqueada por superar los 3 intentos fallidos. "
                        "Contacta al administrador para desbloquearla.",
                    )
                else:
                    messages.error(
                        request,
                        "No se pudo iniciar sesión. Verifique sus credenciales o contacte a "
                        "un administrador si su cuenta está bloqueada.",
                    )
    else:
        form = LoginForm()

    return render(request, 'accounts/login.html', {'form': form})

@login_required
def logout_view(request):
    usuario = request.user
    registrar_evento(
        accion='LOGOUT',
        modulo='Autenticación',
        descripcion=f"Cierre de sesión del usuario {usuario.username}.",
        request=request,
        usuario=usuario
    )
    logout(request)
    messages.info(request, "Ha cerrado sesión correctamente.")
    return redirect('login')

@login_required
@solo_admin
def usuarios_lista(request):
    usuarios = User.objects.select_related('perfil', 'perfil__programa_asignado').order_by('username')
    return render(request, 'accounts/usuarios_lista.html', {'usuarios': usuarios})


@login_required
@solo_admin
@require_POST
def usuario_desbloquear(request, user_id):
    usuario = get_object_or_404(User, id=user_id)
    perfil, _ = PerfilUsuario.objects.get_or_create(user=usuario)
    perfil.intentos_fallidos_login = 0
    perfil.acceso_bloqueado = False
    perfil.save(update_fields=['intentos_fallidos_login', 'acceso_bloqueado'])
    registrar_evento(
        accion='GESTION_USUARIOS',
        modulo='Usuarios',
        descripcion=f"Se desbloqueó el acceso del usuario '{usuario.username}'.",
        request=request,
    )
    messages.success(request, f"Se desbloqueó el acceso de '{usuario.username}'.")
    return redirect('usuarios_lista')


@login_required
@solo_admin
@require_POST
def usuario_eliminar(request, user_id):
    usuario = get_object_or_404(User, id=user_id)
    if usuario.pk == request.user.pk:
        messages.error(request, "No puedes eliminar tu propia cuenta administradora.")
        return redirect('usuarios_lista')
    nombre = usuario.username
    registrar_evento(
        accion='GESTION_USUARIOS',
        modulo='Usuarios',
        descripcion=f"Eliminación del usuario '{nombre}'.",
        request=request,
    )
    usuario.delete()
    messages.success(request, f"Usuario '{nombre}' eliminado correctamente.")
    return redirect('usuarios_lista')


@login_required
@solo_admin
def usuario_crear(request):
    if request.method == 'POST':
        form = UsuarioForm(request.POST)
        if form.is_valid():
            user = form.save(commit=False)
            password = form.cleaned_data.get('password')
            if not password:
                password = 'Cesfam' + user.username + '2026!'
            user.set_password(password)
            user.save()

            # Perfil
            perfil, _ = PerfilUsuario.objects.get_or_create(user=user)
            perfil.rol = form.cleaned_data['rol']
            perfil.rut = form.cleaned_data['rut']
            perfil.telefono = form.cleaned_data['telefono']
            perfil.programa_asignado = form.cleaned_data['programa_asignado']
            perfil.save()

            registrar_evento(
                accion='GESTION_USUARIOS',
                modulo='Usuarios',
                descripcion=f"Creación del usuario '{user.username}' con rol {perfil.get_rol_display()}.",
                request=request
            )
            messages.success(request, f"Usuario '{user.username}' creado exitosamente.")
            return redirect('usuarios_lista')
    else:
        form = UsuarioForm()

    return render(request, 'accounts/usuario_form.html', {'form': form, 'titulo': 'Crear Nuevo Usuario'})

@login_required
@solo_admin
def usuario_editar(request, user_id):
    usuario_obj = get_object_or_404(User, id=user_id)
    perfil, _ = PerfilUsuario.objects.get_or_create(user=usuario_obj)

    if request.method == 'POST':
        form = UsuarioForm(request.POST, instance=usuario_obj)
        if form.is_valid():
            user = form.save(commit=False)
            password = form.cleaned_data.get('password')
            if password:
                user.set_password(password)
            user.save()

            perfil.rol = form.cleaned_data['rol']
            perfil.rut = form.cleaned_data['rut']
            perfil.telefono = form.cleaned_data['telefono']
            perfil.programa_asignado = form.cleaned_data['programa_asignado']
            perfil.save()

            registrar_evento(
                accion='GESTION_USUARIOS',
                modulo='Usuarios',
                descripcion=f"Modificación del usuario '{user.username}' (Rol: {perfil.get_rol_display()}).",
                request=request
            )
            messages.success(request, f"Usuario '{user.username}' actualizado correctamente.")
            return redirect('usuarios_lista')
    else:
        initial = {
            'rol': perfil.rol,
            'rut': perfil.rut,
            'telefono': perfil.telefono,
            'programa_asignado': perfil.programa_asignado,
        }
        form = UsuarioForm(instance=usuario_obj, initial=initial)

    return render(request, 'accounts/usuario_form.html', {'form': form, 'titulo': f'Editar Usuario: {usuario_obj.username}'})


@never_cache
def custom_404_view(request, exception=None, **kwargs):
    if request.user.is_authenticated:
        return_url = reverse('dashboard')
        referer = request.META.get('HTTP_REFERER', '')
        if referer and url_has_allowed_host_and_scheme(
            referer,
            allowed_hosts={request.get_host()},
            require_https=request.is_secure(),
        ):
            try:
                if urlsplit(referer).path != request.path:
                    return_url = referer
            except ValueError:
                pass
    else:
        return_url = reverse('login')

    return render(
        request,
        'errors/404.html',
        {'return_url': return_url},
        status=404,
    )
