from django.urls import path
from . import views

urlpatterns = [
    path('metas/', views.metas_lista, name='metas_lista'),
    path('metas/crear/', views.meta_crear, name='meta_crear'),
    path('metas/<int:meta_id>/editar/', views.meta_editar, name='meta_editar'),
    path('metas/<int:meta_id>/indicadores/crear/', views.indicador_crear, name='indicador_crear'),
    path('indicadores/<int:indicador_id>/editar/', views.indicador_editar, name='indicador_editar'),
    
    path('mapeos/', views.mapeos_lista, name='mapeos_lista'),
    path('mapeos/crear/', views.mapeo_crear, name='mapeo_crear'),
    path('mapeos/<int:mapeo_id>/editar/', views.mapeo_editar, name='mapeo_editar'),
    
    path('programas/', views.programas_lista, name='programas_lista'),
    path('programas/crear/', views.programa_crear, name='programa_crear'),
    path('programas/<int:programa_id>/editar/', views.programa_editar, name='programa_editar'),
]
