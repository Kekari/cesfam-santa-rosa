from django.urls import path
from . import views

urlpatterns = [
    path('', views.dashboard_view, name='dashboard'),
    path('tendencia/', views.dashboard_tendencia_view, name='dashboard_tendencia'),
    path('rem/analisis/', views.rem_analisis_view, name='rem_analisis'),
    path('rem/progresion/', views.rem_progresion_view, name='rem_progresion'),
    path('comparativo/', views.reporte_comparativo_view, name='reporte_comparativo'),
    path('exportar/excel/', views.exportar_excel, name='exportar_excel'),
    path('exportar/csv/', views.exportar_csv, name='exportar_csv'),
]
