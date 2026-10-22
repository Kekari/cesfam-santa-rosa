from django.urls import path
from . import views

urlpatterns = [
    path('subir/', views.rem_subir, name='rem_subir'),
    path('historial/', views.rem_historial, name='rem_historial'),
    path('reprocesar/<int:archivo_id>/', views.rem_reprocesar, name='rem_reprocesar'),
    path('eliminar/<int:archivo_id>/', views.rem_eliminar, name='rem_eliminar'),
    path('log-ajax/<int:archivo_id>/', views.rem_log_ajax, name='rem_log_ajax'),
]
