import os
import sys

# Permite importar el proyecto Django desde la raíz de esta aplicación.
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'cesfam_project.settings')

from cesfam_project.wsgi import application

