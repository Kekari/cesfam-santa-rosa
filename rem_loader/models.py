import os
from django.db import models
from django.contrib.auth.models import User
from metas.models import IndicadorMeta

class ArchivoREM(models.Model):
    MESES_CHOICES = [
        (1, 'Enero'), (2, 'Febrero'), (3, 'Marzo'), (4, 'Abril'),
        (5, 'Mayo'), (6, 'Junio'), (7, 'Julio'), (8, 'Agosto'),
        (9, 'Septiembre'), (10, 'Octubre'), (11, 'Noviembre'), (12, 'Diciembre')
    ]

    archivo = models.FileField(upload_to='rem_uploads/%Y/%m/', verbose_name="Archivo Excel REM (.xlsx)")
    nombre_original = models.CharField(max_length=255, verbose_name="Nombre Original del Archivo")
    ano = models.IntegerField(default=2026, verbose_name="Año del Reporte")
    mes = models.IntegerField(choices=MESES_CHOICES, verbose_name="Mes del Reporte")
    serie = models.CharField(max_length=50, default="REM Consolidado", verbose_name="Serie o Tipo de REM")
    subido_por = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, verbose_name="Subido por")
    subido_el = models.DateTimeField(auto_now_add=True, verbose_name="Fecha de Carga")
    procesado = models.BooleanField(default=False, verbose_name="Procesado Exitosamente")
    log_procesamiento = models.TextField(blank=True, verbose_name="Bitácora de Procesamiento")
    total_indicadores_calculados = models.IntegerField(default=0, verbose_name="Total Indicadores Procesados")

    class Meta:
        verbose_name = "Archivo REM"
        verbose_name_plural = "Archivos REM"
        ordering = ['-ano', '-mes', '-subido_el']

    def __str__(self):
        return f"{self.nombre_original} - {self.get_mes_display()} {self.ano}"

    @property
    def filename_display(self):
        return os.path.basename(self.archivo.name) if self.archivo else ""


class RegistroMedicionREM(models.Model):
    archivo_rem = models.ForeignKey(
        ArchivoREM, 
        on_delete=models.CASCADE, 
        related_name='mediciones',
        verbose_name="Archivo REM de Origen"
    )
    indicador = models.ForeignKey(
        IndicadorMeta, 
        on_delete=models.CASCADE, 
        related_name='mediciones',
        verbose_name="Indicador"
    )
    ano = models.IntegerField(verbose_name="Año")
    mes = models.IntegerField(verbose_name="Mes (1-12)")
    
    valor_numerador = models.DecimalField(max_digits=12, decimal_places=2, default=0, verbose_name="Valor Numerador")
    valor_denominador = models.DecimalField(max_digits=12, decimal_places=2, null=True, blank=True, verbose_name="Valor Denominador")
    resultado_calculado = models.DecimalField(max_digits=10, decimal_places=2, default=0, verbose_name="Resultado Obtenido")
    meta_esperada = models.DecimalField(max_digits=7, decimal_places=2, default=80.00, verbose_name="Meta Esperada")
    porcentaje_cumplimiento = models.DecimalField(max_digits=7, decimal_places=2, default=0, verbose_name="% de Cumplimiento de Meta")
    cumplida = models.BooleanField(default=False, verbose_name="¿Cumple Meta?")
    en_riesgo = models.BooleanField(default=False, verbose_name="¿En Riesgo?")
    
    fecha_registro = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name = "Medición de REM"
        verbose_name_plural = "Mediciones de REM"
        ordering = ['-ano', '-mes', 'indicador__meta__codigo', 'indicador__codigo']
        unique_together = ('indicador', 'ano', 'mes')

    def __str__(self):
        return f"{self.indicador.codigo} ({self.mes}/{self.ano}): {self.resultado_calculado}% (Meta: {self.meta_esperada}%)"


class MetaProgresionREM(models.Model):
    ano = models.IntegerField(verbose_name="Año")
    hoja = models.CharField(max_length=100, verbose_name="Hoja REM")
    seccion = models.CharField(max_length=255, verbose_name="Sección REM")
    tipo_control = models.CharField(max_length=255, verbose_name="Tipo de control")
    valor_meta = models.DecimalField(
        max_digits=12,
        decimal_places=2,
        verbose_name="Meta anual",
    )

    class Meta:
        verbose_name = "Meta de progresión REM"
        verbose_name_plural = "Metas de progresión REM"
        ordering = ['-ano', 'hoja', 'seccion', 'tipo_control']
        constraints = [
            models.UniqueConstraint(
                fields=['ano', 'hoja', 'seccion', 'tipo_control'],
                name='unique_meta_progresion_rem',
            ),
        ]

    def __str__(self):
        return f"{self.hoja} / {self.seccion} / {self.tipo_control} ({self.ano}): {self.valor_meta}"


class MetaMensualProgresionREM(models.Model):
    ano = models.IntegerField(verbose_name="Año")
    mes = models.IntegerField(verbose_name="Mes")
    hoja = models.CharField(max_length=100, verbose_name="Hoja REM")
    seccion = models.CharField(max_length=255, verbose_name="Sección REM")
    tipo_control = models.CharField(max_length=255, verbose_name="Tipo de control")
    valor_meta = models.DecimalField(
        max_digits=12,
        decimal_places=2,
        verbose_name="Meta mensual",
    )

    class Meta:
        verbose_name = "Meta mensual de progresión REM"
        verbose_name_plural = "Metas mensuales de progresión REM"
        ordering = ['-ano', '-mes', 'hoja', 'seccion', 'tipo_control']
        constraints = [
            models.UniqueConstraint(
                fields=['ano', 'mes', 'hoja', 'seccion', 'tipo_control'],
                name='unique_meta_mensual_progresion_rem',
            ),
        ]

    def __str__(self):
        return (
            f"{self.hoja} / {self.seccion} / {self.tipo_control} "
            f"({self.mes}/{self.ano}): {self.valor_meta}"
        )
