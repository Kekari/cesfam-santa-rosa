from django.shortcuts import render
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from accounts.decorators import solo_admin
from .models import RegistroAuditoria

@login_required
@solo_admin
def auditoria_lista(request):
    """
    Bitácora de auditoría transaccional institucional (RF-12).
    Solo accesible para el Administrador / Gestor de Información.
    """
    accion_filtro = request.GET.get('accion', '')
    usuario_filtro = request.GET.get('usuario', '')

    registros = RegistroAuditoria.objects.all().order_by('-fecha_hora')

    if accion_filtro:
        registros = registros.filter(accion=accion_filtro)
    if usuario_filtro:
        registros = registros.filter(nombre_usuario__icontains=usuario_filtro)

    paginator = Paginator(registros, 25)
    page_number = request.GET.get('page')
    page_obj = paginator.get_page(page_number)

    acciones_disponibles = RegistroAuditoria.ACCIONES_CHOICES

    return render(request, 'auditoria/auditoria_lista.html', {
        'page_obj': page_obj,
        'acciones': acciones_disponibles,
        'accion_filtro': accion_filtro,
        'usuario_filtro': usuario_filtro,
    })
