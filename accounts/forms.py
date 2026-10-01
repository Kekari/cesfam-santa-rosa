from django import forms
from django.contrib.auth.models import User
from .models import PerfilUsuario
from metas.models import ProgramaSalud

class LoginForm(forms.Form):
    username = forms.CharField(
        widget=forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Nombre de usuario', 'autofocus': True}),
        label="Usuario"
    )
    password = forms.CharField(
        widget=forms.PasswordInput(attrs={'class': 'form-control', 'placeholder': 'Contraseña'}),
        label="Contraseña"
    )

class UsuarioForm(forms.ModelForm):
    first_name = forms.CharField(max_length=50, required=True, label="Nombres", widget=forms.TextInput(attrs={'class': 'form-control'}))
    last_name = forms.CharField(max_length=50, required=True, label="Apellidos", widget=forms.TextInput(attrs={'class': 'form-control'}))
    email = forms.EmailField(required=True, label="Correo Electrónico", widget=forms.EmailInput(attrs={'class': 'form-control'}))
    password = forms.CharField(
        required=False, 
        label="Contraseña (dejar en blanco para no modificar)", 
        widget=forms.PasswordInput(attrs={'class': 'form-control'})
    )
    
    rol = forms.ChoiceField(
        choices=PerfilUsuario.ROL_CHOICES, 
        label="Rol Institucional", 
        widget=forms.Select(attrs={'class': 'form-select'})
    )
    rut = forms.CharField(
        max_length=15, 
        required=False, 
        label="RUT", 
        widget=forms.TextInput(attrs={'class': 'form-control', 'placeholder': '12.345.678-9'})
    )
    telefono = forms.CharField(
        max_length=20, 
        required=False, 
        label="Teléfono", 
        widget=forms.TextInput(attrs={'class': 'form-control'})
    )
    programa_asignado = forms.ModelChoiceField(
        queryset=ProgramaSalud.objects.filter(activo=True),
        required=False,
        label="Programa Asignado (Solo para Jefes de Programa)",
        widget=forms.Select(attrs={'class': 'form-select'})
    )

    class Meta:
        model = User
        fields = ['username', 'first_name', 'last_name', 'email']
        widgets = {
            'username': forms.TextInput(attrs={'class': 'form-control'}),
        }
