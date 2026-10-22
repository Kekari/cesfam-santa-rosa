import os
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from django.http import JsonResponse
from django.views.decorators.http import require_POST
from .models import ArchivoREM, RegistroMedicionREM
from .forms import SubirArchivoREMForm
from .services import procesar_archivo_rem
from accounts.decorators import puede_cargar_rem
from auditoria.models import registrar_evento

@login_required
@puede_cargar_rem
def rem_subir(request):
    if request.method == 'POST':
        form = SubirArchivoREMForm(request.POST, request.FILES)
        if form.is_valid():
            archivo_rem = form.save(commit=False)
            archivo_rem.subido_por = request.user
            archivo_rem.nombre_original = os.path.basename(request.FILES['archivo'].name)
            archivo_rem.save()

            # Procesamiento automático del archivo Excel
            ok, mensaje = procesar_archivo_rem(archivo_rem.id, request=request)
            if ok:
                messages.success(request, f"¡Archivo '{archivo_rem.nombre_original}' cargado y procesado exitosamente! {mensaje}")
            else:
                messages.warning(request, f"El archivo se subió pero con advertencias: {mensaje}")

            return redirect('rem_historial')
    else:
        form = SubirArchivoREMForm(initial={'ano': 2026, 'mes': 3})

    return render(request, 'rem_loader/subir_rem.html', {'form': form})

@login_required
def rem_historial(request):
    perfil = getattr(request.user, 'perfil', None)
    puede_subir = perfil.puede_cargar_rem() if perfil else request.user.is_superuser
    
    archivos = ArchivoREM.objects.select_related('subido_por').order_by('-ano', '-mes', '-subido_el')
    return render(request, 'rem_loader/historial_rem.html', {
        'archivos': archivos,
        'puede_subir': puede_subir
    })

@login_required
@puede_cargar_rem
def rem_reprocesar(request, archivo_id):
    archivo_rem = get_object_or_404(ArchivoREM, id=archivo_id)
    ok, mensaje = procesar_archivo_rem(archivo_rem.id, request=request)
    if ok:
        messages.success(request, f"Recálculo completado: {mensaje}")
    else:
        messages.error(request, f"Error al re-procesar: {mensaje}")
    return redirect('rem_historial')

@login_required
@puede_cargar_rem
@require_POST
def rem_eliminar(request, archivo_id):
    archivo_rem = get_object_or_404(ArchivoREM, id=archivo_id)
    nombre = archivo_rem.nombre_original
    mediciones = archivo_rem.mediciones.count()

    ruta = archivo_rem.archivo.name if archivo_rem.archivo else ""
    storage = archivo_rem.archivo.storage if archivo_rem.archivo else None
    archivo_rem.delete()

    if storage and ruta and storage.exists(ruta):
        storage.delete(ruta)

    registrar_evento(
        accion='ELIMINAR_REM',
        modulo='REM',
        descripcion=(
            f"Se eliminó el archivo REM '{nombre}' ({mediciones} mediciones asociadas)."
        ),
        request=request,
        usuario=request.user,
    )
    messages.success(request, f"Planilla '{nombre}' eliminada correctamente.")
    return redirect('rem_historial')

@login_required
def rem_log_ajax(request, archivo_id):
    archivo_rem = get_object_or_404(ArchivoREM, id=archivo_id)
    return JsonResponse({
        'nombre': archivo_rem.nombre_original,
        'ano': archivo_rem.ano,
        'mes': archivo_rem.get_mes_display(),
        'procesado': archivo_rem.procesado,
        'calculados': archivo_rem.total_indicadores_calculados,
        'log': archivo_rem.log_procesamiento or "Sin información de bitácora registrada."
    })
