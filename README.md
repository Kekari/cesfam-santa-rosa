# Plataforma de Gestión de Metas Sanitarias - CESFAM Santa Rosa (Temuco)

Sistema web integral desarrollado para la gestión, parametrización, procesamiento de planillas **REM (Resúmenes Estadísticos Mensuales del MINSAL)** y monitoreo del cumplimiento de **Metas Sanitarias** (Ley 19.813 y afines) en la Atención Primaria de Salud (APS).

---

## 🛠️ Stack Tecnológico
* **Frontend**: HTML5 semántico, CSS3 moderno (diseño institucional clínico y responsivo), JavaScript ES6+ y [Chart.js 4](https://www.chartjs.org/) para visualizaciones gráficas interactivas.
* **Backend**: Python 3.14 con el framework [Django 5.2](https://www.djangoproject.com/).
* **Base de Datos**: MySQL (WAMP, administrable desde phpMyAdmin), con SQLite opcional para desarrollo local.
* **Procesamiento de Planillas**: `openpyxl` para lectura dinámica de archivos `.xlsx` y `.xlsm`.

---

## 🚀 Puesta en Marcha Rápida

### Preparar el entorno en Windows
Desde PowerShell, en la carpeta del proyecto:

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

En los comandos siguientes, usa `.\.venv\Scripts\python.exe` en lugar de `python`, o activa el entorno virtual antes de ejecutarlos.

### 1. Conexión a MySQL (WAMP)
Crea la base `cesfam_santa_rosa` en phpMyAdmin y configura el archivo [`.env`](.env) de la raíz, que es el único archivo de configuración del proyecto:

```env
DB_ENGINE=mysql
MYSQL_DATABASE=cesfam_santa_rosa
MYSQL_USER=tu_usuario
MYSQL_PASSWORD=tu_contraseña
MYSQL_HOST=127.0.0.1
MYSQL_PORT=3306
```*(Con `DB_ENGINE=sqlite` se usa la base local `db.sqlite3`).*

### 2. Migrar la Base de Datos
```bash
python manage.py migrate
```

### 3. Cargar Datos Iniciales de Demostración (Seed Data)
Puebla programas de salud, metas sanitarias reales (Ley 19.813), mapeo de celdas REM, mediciones históricas (2024-2026) y usuarios por perfil:
```bash
python manage.py seed_data
```

### 4. Iniciar el Servidor de Desarrollo
```bash
python manage.py runserver
```
Ingresa desde tu navegador a: **[http://127.0.0.1:8000/](http://127.0.0.1:8000/)**

---

## 👥 Usuarios de Prueba y Matriz de Roles (RBAC)

Todos los usuarios de prueba tienen la contraseña: **`cesfam2026!`**

| Usuario | Rol Institucional | Permisos y Alcance |
| :--- | :--- | :--- |
| **`admin`** | Gestor de Información (Admin) | Acceso total: Gestión de usuarios, parametrización de celdas, subida de REM, bitácora de auditoría y reportes. |
| **`directora`** | Directora del CESFAM | Visualización de todos los dashboards y reportes, exportación a Excel/CSV. *Restricción: No modifica parámetros ni sube REM.* |
| **`subdireccion`** | Subdirección Clínica y Adm. | Visualización total, carga de REM, ajuste y parametrización de celdas REM. |
| **`jefe_cardio`** | Jefe de Programa (Cardiovascular) | Dashboard y reportes restringidos al **Programa de Salud Cardiovascular** y transversales. Exportación de su área. |
| **`jefe_infantil`** | Jefe de Programa (Infantil) | Dashboard y reportes restringidos al **Programa Infantil** y transversales. |

---

## 📊 Módulos y Requerimientos Implementados

* **RF-01 & RF-02 (Autenticación y Roles)**: Control de acceso RBAC estricto según perfil institucional.
* **RF-03 (Carga Manual de REM)**: Subida de archivos Excel (`.xlsx` o `.xlsm`), lectura de celdas y cálculo automático de numeradores, denominadores y % de cumplimiento.
* **RF-04 & RF-11 (Parametrización Dinámica sin Programación)**: Panel donde el Gestor o Subdirección pueden cambiar la hoja y celda de origen de cualquier indicador si el MINSAL traslada filas o columnas mes a mes.
* **Dashboard General REM para Administración, Dirección y Subdirección**: Filtros por año, sección REM, hoja REM y mes; evalúa cada tipo de control por sección usando la meta mensual registrada en Progresión REM. El cumplimiento global es el promedio del avance de los controles con meta: cumplida desde 100%, en riesgo desde 85% y no cumplida bajo 85%. Los controles sin meta mensual no se incluyen.
* **Dashboard de jefaturas**: Conserva la vista anterior restringida al programa asignado y programas transversales; no expone el avance global por secciones REM.
* **Análisis REM-A02**: Los resúmenes de las secciones C y D suman los totales por sexo de sus categorías. Una persona puede estar incluida en más de una categoría, por lo que estas sumas no representan necesariamente personas únicas.
* **RF-05, RF-06 & RF-08 (Dashboards y Reportes Gráficos)**: KPIs de avance y estado, gráfico comparativo del avance frente al 100%, distribución de estados, evolución mensual y detalle por sección/tipo de control.
* **RF-07 (Comparativas Históricas)**: Comparación interanual (2024 vs 2025 vs 2026) con gráficos y matrices mensuales.
* **RF-09 (Exportación de Datos - Reemplazo de Power BI)**: Exportación de los filtros y resultados visibles del dashboard en **Excel (.xlsx)** o **CSV**; las jefaturas siguen exportando únicamente datos autorizados para sus programas.