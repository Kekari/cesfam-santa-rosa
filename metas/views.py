from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from django.db.models import Q
from .models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM
from .forms import ProgramaSaludForm, MetaSanitariaForm, IndicadorMetaForm, MapeoCeldaREMForm
from accounts.decorators import puede_parametrizar
from auditoria.models import registrar_evento

@login_required
def metas_lista(request):
    perfil = getattr(request.user, 'perfil', None)
    qs_metas = MetaSanitaria.objects.select_related('programa').prefetch_related('indicadores', 'indicadores__mapeos').all()

    # Si es Jefe de Programa, filtrar por su programa o transversales
    if perfil and perfil.es_jefe_programa:
        prog = perfil.programa_asignado
        if prog:
            qs_metas = qs_metas.filter(Q(programa=prog) | Q(programa__es_transversal=True))
        else:
            qs_metas = qs_metas.filter(programa__es_transversal=True)

    return render(request, 'metas/metas_lista.html', {
        'metas': qs_metas,
        'puede_editar': perfil.puede_parametrizar() if perfil else request.user.is_superuser
    })

@login_required
@puede_parametrizar
def meta_crear(request):
    if request.method == 'POST':
        form = MetaSanitariaForm(request.POST)
        if form.is_valid():
            meta = form.save()
            registrar_evento(
                accion='CREAR_PARAMETRO',
                modulo='Metas',
                descripcion=f"Creación de Meta Sanitaria '{meta.codigo}: {meta.nombre}'.",
                request=request
            )
            messages.success(request, f"Meta '{meta.codigo}' creada exitosamente.")
            return redirect('metas_lista')
    else:
        form = MetaSanitariaForm()

    return render(request, 'metas/meta_form.html', {'form': form, 'titulo': 'Crear Meta Sanitaria'})

@login_required
@puede_parametrizar
def meta_editar(request, meta_id):
    meta = get_object_or_404(MetaSanitaria, id=meta_id)
    if request.method == 'POST':
        form = MetaSanitariaForm(request.POST, instance=meta)
        if form.is_valid():
            meta = form.save()
            registrar_evento(
                accion='EDITAR_PARAMETRO',
                modulo='Metas',
                descripcion=f"Modificación de Meta Sanitaria '{meta.codigo}'.",
                request=request
            )
            messages.success(request, f"Meta '{meta.codigo}' actualizada.")
            return redirect('metas_lista')
    else:
        form = MetaSanitariaForm(instance=meta)

    return render(request, 'metas/meta_form.html', {'form': form, 'titulo': f'Editar Meta: {meta.codigo}'})

@login_required
@puede_parametrizar
def indicador_crear(request, meta_id):
    meta = get_object_or_404(MetaSanitaria, id=meta_id)
    if request.method == 'POST':
        form = IndicadorMetaForm(request.POST)
        if form.is_valid():
            indicador = form.save()
            registrar_evento(
                accion='CREAR_PARAMETRO',
                modulo='Indicadores',
                descripcion=f"Creación de Indicador '{indicador.codigo}' para la meta {meta.codigo}.",
                request=request
            )
            messages.success(request, f"Indicador '{indicador.codigo}' creado exitosamente.")
            return redirect('metas_lista')
    else:
        form = IndicadorMetaForm(initial={'meta': meta})

    return render(request, 'metas/indicador_form.html', {'form': form, 'titulo': f'Nuevo Indicador para Meta {meta.codigo}'})

@login_required
@puede_parametrizar
def indicador_editar(request, indicador_id):
    indicador = get_object_or_404(IndicadorMeta, id=indicador_id)
    if request.method == 'POST':
        form = IndicadorMetaForm(request.POST, instance=indicador)
        if form.is_valid():
            indicador = form.save()
            registrar_evento(
                accion='EDITAR_PARAMETRO',
                modulo='Indicadores',
                descripcion=f"Modificación de Indicador '{indicador.codigo}'.",
                request=request
            )
            messages.success(request, f"Indicador '{indicador.codigo}' actualizado.")
            return redirect('metas_lista')
    else:
        form = IndicadorMetaForm(instance=indicador)

    return render(request, 'metas/indicador_form.html', {'form': form, 'titulo': f'Editar Indicador: {indicador.codigo}'})

@login_required
def mapeos_lista(request):
    """
    Panel central de parametrización de celdas de las hojas REM (RF-04, RF-11).
    """
    perfil = getattr(request.user, 'perfil', None)
    ano_filtro = request.GET.get('ano', '2026')
    try:
        ano_filtro = int(ano_filtro)
    except ValueError:
        ano_filtro = 2026

    mapeos = MapeoCeldaREM.objects.filter(ano=ano_filtro).select_related(
        'indicador', 'indicador__meta', 'indicador__meta__programa'
    ).order_by('indicador__codigo')

    anos_disponibles = MapeoCeldaREM.objects.values_list('ano', flat=True).distinct().order_by('-ano')
    if not anos_disponibles:
        anos_disponibles = [2026, 2025]

    return render(request, 'metas/mapeos_lista.html', {
        'mapeos': mapeos,
        'ano_filtro': ano_filtro,
        'anos_disponibles': anos_disponibles,
        'puede_editar': perfil.puede_parametrizar() if perfil else request.user.is_superuser
    })

@login_required
@puede_parametrizar
def mapeo_crear(request):
    if request.method == 'POST':
        form = MapeoCeldaREMForm(request.POST)
        if form.is_valid():
            mapeo = form.save()
            registrar_evento(
                accion='CREAR_PARAMETRO',
                modulo='Parametrización REM',
                descripcion=f"Nuevo mapeo de celda para indicador {mapeo.indicador.codigo}: Hoja '{mapeo.nombre_hoja}', Num '{mapeo.celda_numerador}'.",
                request=request
            )
            messages.success(request, f"Mapeo de celdas guardado correctamente.")
            return redirect('mapeos_lista')
    else:
        form = MapeoCeldaREMForm()

    return render(request, 'metas/mapeo_form.html', {'form': form, 'titulo': 'Configurar Nuevo Mapeo de Celdas REM'})

@login_required
@puede_parametrizar
def mapeo_editar(request, mapeo_id):
    mapeo = get_object_or_404(MapeoCeldaREM, id=mapeo_id)
    if request.method == 'POST':
        form = MapeoCeldaREMForm(request.POST, instance=mapeo)
        if form.is_valid():
            mapeo = form.save()
            registrar_evento(
                accion='EDITAR_PARAMETRO',
                modulo='Parametrización REM',
                descripcion=f"Modificación de celda para {mapeo.indicador.codigo}: Hoja '{mapeo.nombre_hoja}', Num '{mapeo.celda_numerador}', Denom '{mapeo.celda_denominador or 'N/A'}'.",
                request=request
            )
            messages.success(request, f"Ubicación de celdas para {mapeo.indicador.codigo} actualizada con éxito.")
            return redirect('mapeos_lista')
    else:
        form = MapeoCeldaREMForm(instance=mapeo)

    return render(request, 'metas/mapeo_form.html', {'form': form, 'titulo': f'Modificar Coordenadas de Celda: {mapeo.indicador.codigo}'})

@login_required
def programas_lista(request):
    perfil = getattr(request.user, 'perfil', None)
    programas = ProgramaSalud.objects.all()
    return render(request, 'metas/programas_lista.html', {
        'programas': programas,
        'puede_editar': perfil.puede_parametrizar() if perfil else request.user.is_superuser
    })

@login_required
@puede_parametrizar
def programa_crear(request):
    if request.method == 'POST':
        form = ProgramaSaludForm(request.POST)
        if form.is_valid():
            prog = form.save()
            registrar_evento(
                accion='CREAR_PARAMETRO',
                modulo='Programas',
                descripcion=f"Nuevo programa de salud '{prog.codigo}: {prog.nombre}'.",
                request=request
            )
            messages.success(request, f"Programa '{prog.nombre}' creado.")
            return redirect('programas_lista')
    else:
        form = ProgramaSaludForm()
    return render(request, 'metas/programa_form.html', {'form': form, 'titulo': 'Crear Programa de Salud'})

@login_required
@puede_parametrizar
def programa_editar(request, programa_id):
    prog = get_object_or_404(ProgramaSalud, id=programa_id)
    if request.method == 'POST':
        form = ProgramaSaludForm(request.POST, instance=prog)
        if form.is_valid():
            prog = form.save()
            registrar_evento(
                accion='EDITAR_PARAMETRO',
                modulo='Programas',
                descripcion=f"Modificación del programa '{prog.codigo}'.",
                request=request
            )
            messages.success(request, f"Programa '{prog.nombre}' actualizado.")
            return redirect('programas_lista')
    else:
        form = ProgramaSaludForm(instance=prog)
    return render(request, 'metas/programa_form.html', {'form': form, 'titulo': f'Editar Programa: {prog.nombre}'})
