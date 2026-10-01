from django import forms
from .models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM

class ProgramaSaludForm(forms.ModelForm):
    class Meta:
        model = ProgramaSalud
        fields = ['codigo', 'nombre', 'descripcion', 'es_transversal', 'activo']
        widgets = {
            'codigo': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: PSC'}),
            'nombre': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: Programa Salud Cardiovascular'}),
            'descripcion': forms.Textarea(attrs={'class': 'form-control', 'rows': 3}),
            'es_transversal': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
            'activo': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
        }

class MetaSanitariaForm(forms.ModelForm):
    class Meta:
        model = MetaSanitaria
        fields = ['codigo', 'nombre', 'programa', 'ano_vigencia', 'ponderacion', 'meta_esperada', 'unidad_medida', 'descripcion', 'activo']
        widgets = {
            'codigo': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: META-01'}),
            'nombre': forms.TextInput(attrs={'class': 'form-control'}),
            'programa': forms.Select(attrs={'class': 'form-select'}),
            'ano_vigencia': forms.NumberInput(attrs={'class': 'form-control'}),
            'ponderacion': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.1'}),
            'meta_esperada': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.1'}),
            'unidad_medida': forms.TextInput(attrs={'class': 'form-control'}),
            'descripcion': forms.Textarea(attrs={'class': 'form-control', 'rows': 2}),
            'activo': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
        }

class IndicadorMetaForm(forms.ModelForm):
    class Meta:
        model = IndicadorMeta
        fields = ['meta', 'codigo', 'nombre', 'tipo_formula', 'descripcion_calculo', 'activo']
        widgets = {
            'meta': forms.Select(attrs={'class': 'form-select'}),
            'codigo': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: IND-01-A'}),
            'nombre': forms.TextInput(attrs={'class': 'form-control'}),
            'tipo_formula': forms.Select(attrs={'class': 'form-select'}),
            'descripcion_calculo': forms.Textarea(attrs={'class': 'form-control', 'rows': 2}),
            'activo': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
        }

class MapeoCeldaREMForm(forms.ModelForm):
    class Meta:
        model = MapeoCeldaREM
        fields = [
            'indicador', 'nombre_hoja', 'celda_numerador', 'etiqueta_numerador',
            'celda_denominador', 'etiqueta_denominador', 'ano', 'mes_desde', 'mes_hasta',
            'observacion', 'activo'
        ]
        widgets = {
            'indicador': forms.Select(attrs={'class': 'form-select'}),
            'nombre_hoja': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: Sección A o A03'}),
            'celda_numerador': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: F18'}),
            'etiqueta_numerador': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Descripción del dato'}),
            'celda_denominador': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: F30 (opcional)'}),
            'etiqueta_denominador': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Descripción del total'}),
            'ano': forms.NumberInput(attrs={'class': 'form-control'}),
            'mes_desde': forms.NumberInput(attrs={'class': 'form-control', 'min': 1, 'max': 12}),
            'mes_hasta': forms.NumberInput(attrs={'class': 'form-control', 'min': 1, 'max': 12}),
            'observacion': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: Cambio de formato MINSAL mes de marzo'}),
            'activo': forms.CheckboxInput(attrs={'class': 'form-check-input'}),
        }
