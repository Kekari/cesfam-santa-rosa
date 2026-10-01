from django.db import models

class ProgramaSalud(models.Model):
    codigo = models.CharField(max_length=20, unique=True, verbose_name="Código de Programa")
    nombre = models.CharField(max_length=150, verbose_name="Nombre del Programa")
    descripcion = models.TextField(blank=True, verbose_name="Descripción")
    es_transversal = models.BooleanField(
        default=False, 
        verbose_name="¿Es Transversal?",
        help_text="Programas transversales visibles por todos los jefes de programa"
    )
    activo = models.BooleanField(default=True, verbose_name="Activo")
    creado_el = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name = "Programa de Salud"
        verbose_name_plural = "Programas de Salud"
        ordering = ['nombre']

    def __str__(self):
        return f"[{self.codigo}] {self.nombre}"


class MetaSanitaria(models.Model):
    codigo = models.CharField(max_length=30, unique=True, verbose_name="Código de la Meta")
    nombre = models.CharField(max_length=250, verbose_name="Nombre de la Meta")
    programa = models.ForeignKey(ProgramaSalud, on_delete=models.CASCADE, related_name='metas', verbose_name="Programa")
    descripcion = models.TextField(blank=True, verbose_name="Descripción y Fundamento")
    ano_vigencia = models.IntegerField(default=2026, verbose_name="Año de Vigencia")
    ponderacion = models.DecimalField(
        max_digits=5, decimal_places=2, default=10.00,
        verbose_name="Ponderación (%)",
        help_text="Ponderación de la meta en la evaluación anual (0-100%)"
    )
    meta_esperada = models.DecimalField(
        max_digits=7, decimal_places=2, default=80.00,
        verbose_name="Meta Esperada (%)",
        help_text="Valor o porcentaje esperado de cumplimiento"
    )
    unidad_medida = models.CharField(max_length=30, default="%", verbose_name="Unidad de Medida")
    activo = models.BooleanField(default=True, verbose_name="Activa")
    creado_el = models.DateTimeField(auto_now_add=True)
    actualizado_el = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Meta Sanitaria"
        verbose_name_plural = "Metas Sanitarias"
        ordering = ['codigo']

    def __str__(self):
        return f"{self.codigo} - {self.nombre} ({self.ano_vigencia})"


class IndicadorMeta(models.Model):
    TIPO_FORMULA_CHOICES = [
        ('PORCENTAJE', 'Porcentaje: (Numerador / Denominador) * 100'),
        ('TASA', 'Tasa: (Numerador / Denominador) * 1000'),
        ('DIRECTO', 'Valor Directo: Numerador'),
        ('SUMA', 'Suma de Componentes'),
    ]

    meta = models.ForeignKey(MetaSanitaria, on_delete=models.CASCADE, related_name='indicadores', verbose_name="Meta Asociada")
    codigo = models.CharField(max_length=30, verbose_name="Código Indicador")
    nombre = models.CharField(max_length=250, verbose_name="Nombre del Indicador")
    tipo_formula = models.CharField(max_length=20, choices=TIPO_FORMULA_CHOICES, default='PORCENTAJE', verbose_name="Tipo de Fórmula")
    descripcion_calculo = models.TextField(blank=True, verbose_name="Detalle de la Fórmula y Criterios")
    activo = models.BooleanField(default=True, verbose_name="Activo")

    class Meta:
        verbose_name = "Indicador de Meta"
        verbose_name_plural = "Indicadores de Metas"
        ordering = ['codigo']

    def __str__(self):
        return f"{self.codigo}: {self.nombre}"


class MapeoCeldaREM(models.Model):
    """
    Parametrización dinámica de ubicación de celdas en las planillas Excel REM.
    Permite modificar la hoja y celda de origen sin tocar código (RF-04, RF-11).
    """
    indicador = models.ForeignKey(IndicadorMeta, on_delete=models.CASCADE, related_name='mapeos', verbose_name="Indicador")
    nombre_hoja = models.CharField(
        max_length=100, 
        verbose_name="Nombre de Hoja REM",
        help_text="Ejemplo: 'Sección A', 'A03', 'Hoja1'"
    )
    celda_numerador = models.CharField(
        max_length=15, 
        verbose_name="Celda Numerador",
        help_text="Ejemplo: 'F18', 'D25'"
    )
    etiqueta_numerador = models.CharField(
        max_length=200, 
        blank=True, 
        verbose_name="Descripción Numerador",
        help_text="Ej: Personas DM2 con HbA1c menor a 7%"
    )
    celda_denominador = models.CharField(
        max_length=15, 
        blank=True, 
        null=True, 
        verbose_name="Celda Denominador",
        help_text="Ejemplo: 'F30'. Dejar vacío si la fórmula es de valor directo."
    )
    etiqueta_denominador = models.CharField(
        max_length=200, 
        blank=True, 
        null=True,
        verbose_name="Descripción Denominador",
        help_text="Ej: Total personas diabéticas bajo control"
    )
    ano = models.IntegerField(default=2026, verbose_name="Año de Vigencia del Mapeo")
    mes_desde = models.IntegerField(default=1, verbose_name="Mes Desde (1-12)")
    mes_hasta = models.IntegerField(default=12, verbose_name="Mes Hasta (1-12)")
    observacion = models.CharField(max_length=255, blank=True, verbose_name="Observaciones / Cambios Ministeriales")
    activo = models.BooleanField(default=True, verbose_name="Activo")
    actualizado_el = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Mapeo de Celda REM"
        verbose_name_plural = "Mapeos de Celdas REM"
        ordering = ['-ano', 'indicador__codigo']

    def __str__(self):
        denom = f" / {self.celda_denominador}" if self.celda_denominador else ""
        return f"[{self.indicador.codigo}] {self.nombre_hoja} -> Num: {self.celda_numerador}{denom} ({self.ano})"
