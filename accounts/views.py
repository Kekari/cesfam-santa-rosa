from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.contrib.auth.models import User
from django.contrib import messages
from .models import PerfilUsuario
from .forms import LoginForm, UsuarioForm
from .decorators import solo_admin
from auditoria.models import registrar_evento

def login_view(request):
    if request.user.is_authenticated:
        return redirect('dashboard')

    if request.method == 'POST':
        form = LoginForm(request.POST)
        if form.is_valid():
            username = form.cleaned_data['username']
            password = form.cleaned_data['password']
            user = authenticate(request, username=username, password=password)
            if user is not None:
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
            else:
                messages.error(request, "Credenciales incorrectas. Verifique su usuario y contraseña.")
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
