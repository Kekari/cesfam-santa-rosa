from django import forms
from .models import ArchivoREM

class SubirArchivoREMForm(forms.ModelForm):
    class Meta:
        model = ArchivoREM
        fields = ['archivo', 'ano', 'mes', 'serie']
        widgets = {
            'archivo': forms.FileInput(attrs={'class': 'form-control', 'accept': '.xlsx,.xlsm'}),
            'ano': forms.NumberInput(attrs={'class': 'form-control', 'value': 2026}),
            'mes': forms.Select(attrs={'class': 'form-select'}),
            'serie': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Ej: REM Serie A03 / Consolidado'}),
        }

    def clean_archivo(self):
        archivo = self.cleaned_data.get('archivo')
        if archivo:
            ext = archivo.name.split('.')[-1].lower()
            if ext not in ['xlsx', 'xlsm']:
                raise forms.ValidationError("Solo se permiten archivos de Excel con extensión .xlsx o .xlsm")
        return archivo
