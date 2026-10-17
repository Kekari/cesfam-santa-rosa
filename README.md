# Plataforma de Gestión de Metas Sanitarias - CESFAM Santa Rosa (Temuco)

Sistema web integral desarrollado para la gestión, parametrización, procesamiento de planillas **REM (Resúmenes Estadísticos Mensuales del MINSAL)** y monitoreo del cumplimiento de **Metas Sanitarias** (Ley 19.813 y afines) en la Atención Primaria de Salud (APS).

---

## 🛠️ Stack Tecnológico
* **Frontend**: HTML5 semántico, CSS3 moderno (diseño institucional clínico y responsivo), JavaScript ES6+ y [Chart.js 4](https://www.chartjs.org/) para visualizaciones gráficas interactivas.
* **Backend**: Python 3.14 con el framework [Django 5.2](https://www.djangoproject.com/).
* **Base de Datos**: [SupaBase](https://supabase.com/) (PostgreSQL en la nube) con fallback transparente a SQLite para desarrollo local inmediato.
* **Procesamiento de Planillas**: `openpyxl` para lectura dinámica de archivos `.xlsx` y `.xlsm`.

---

## 🚀 Puesta en Marcha Rápida

### 1. Conexión a Supabase (PostgreSQL)
Abre el archivo [`.env`](.env) en la raíz del proyecto y configura tu base de datos de Supabase:

```env
# Opción directa por URI (obtenida en Supabase -> Project Settings -> Database):
DATABASE_URL=postgresql://postgres.xxxxxx:[TU-PASSWORD]@aws-0-sa-east-1.pooler.supabase.com:6543/postgres

# O por variables individuales:
SUPABASE_DB_HOST=db.xxxxxx.supabase.co
SUPABASE_DB_NAME=postgres
SUPABASE_DB_USER=postgres
SUPABASE_DB_PASSWORD=[TU-PASSWORD]
SUPABASE_DB_PORT=5432
```
*(Si dejas estas variables vacías, el sistema utilizará automáticamente la base de datos SQLite local pre-poblada).*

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
| **`jefe_cardio`** | Jefe de Programa (Cardiovascular) | Dashboard y reportes aislados para el **Programa de Salud Cardiovascular** y transversales. Exportación de su área. |
| **`jefe_infantil`** | Jefe de Programa (Infantil) | Dashboard y reportes para el **Programa Infantil** y transversales. |

---

## 📊 Módulos y Requerimientos Implementados

* **RF-01 & RF-02 (Autenticación y Roles)**: Control de acceso RBAC estricto según perfil institucional.
* **RF-03 (Carga Manual de REM)**: Subida de archivos Excel (`.xlsx` o `.xlsm`), lectura de celdas y cálculo automático de numeradores, denominadores y % de cumplimiento.
* **RF-04 & RF-11 (Parametrización Dinámica sin Programación)**: Panel donde el Gestor o Subdirección pueden cambiar la hoja y celda de origen de cualquier indicador si el MINSAL traslada filas o columnas mes a mes.
* **RF-05, RF-06 & RF-08 (Dashboards y Reportes Gráficos)**: 
  * Tarjetas de KPIs (Cumplimiento global, cumplidas, en alerta, no cumplidas).
  * Gráfico de Barras (Cumplimiento vs. Meta esperada).
  * Gráfico de Dona (Distribución de estados).
  * Gráfico de Líneas (Evolución histórica mensual).
  * Tabla con semáforo de alerta (Verde, Amarillo, Rojo).
* **RF-07 (Comparativas Históricas)**: Comparación interanual (2024 vs 2025 vs 2026) con gráficos y matrices mensuales.
* **RF-09 (Exportación de Datos - Reemplazo de Power BI)**: Botones para descargar reportes completos en **Excel (.xlsx)** con estilos institucionales o en **CSV** estructurado.
* **Análisis de hojas REM**: Consulta cada hoja (por ejemplo, `REM-A01`) de una planilla cargada, agrupada por sus secciones y con una tabla visual independiente por tipo de control. Los filtros de sección y tipo de control limitan los rangos etarios a los encabezados válidos de cada sección (A, B, C, D y F); al cambiar de sección o control se reinicia el rango si ya no aplica. En las secciones A y B, Masculino y Femenino se presentan como columnas propias complementarias. En la sección B también se muestran Control con presencia del padre para menores de 1 año y para el tramo de 1 año a 3 años, 11 meses y 29 días, además de SENAME, Mejor Niñez, Pueblos originarios y Migrantes. En la sección C, los totales de Masculino y Femenino, Pueblos originarios, Migrantes y Extensión Horaria (PRAPS) se presentan como columnas propias; el desglose por sexo de cada rango etario se conserva aparte cuando está disponible en el Excel. La sección D muestra el total combinado y el desglose Masculino/Femenino para 10–14 y 15–19 años, el desglose por Espacio Amigable, otros espacios del establecimiento de salud, establecimientos educacionales y otros lugares fuera del establecimiento, además de Pueblos originarios, Migrantes, SENAME y Mejor Niñez del total de la sección. En la sección E, una tabla única resume Pueblos originarios, Migrantes, SENAME y Mejor Niñez sin repetir los cursos; la tabla de indicadores organiza los datos por curso (Kínder a Cuarto básico) e incluye al pie el total de establecimientos educacionales cuando está informado en el archivo. Los encabezados complementarios de A y B no se repiten en el filtro etario. En las demás secciones, Masculino y Femenino aparecen en la tabla etaria solo cuando el REM desglosa cada rango por sexo. Cada tabla responde a los filtros aplicados y omite la columna de total general. En la sección A también se muestran, por profesional y según las columnas originales del REM, Control con acompañante, Acompañamiento Parental, Espacios Amigables/Adolescentes, SENAME, Mejor Niñez, Pueblos originarios, Migrantes y Personas con discapacidad, separados del desglose etario.
* **Progresión REM**: Gráfico de barras mensual por hoja REM y año. La suma es referencial porque una planilla puede repetir datos en distintos desgloses y no equivale necesariamente a personas únicas.
* **Sección F del análisis REM**: Para cada tipo de control muestra Migrantes y Pueblos originarios en una tabla complementaria encima del desglose etario, y omite la columna Profesional porque la sección no define un profesional designado.
* **Secciones G, G.1 y G.2 del análisis REM**: Presentan una tabla única por rango etario con Normales, Inadecuados, Atípicos, Positivos (HPV, NIE I, NIE II, NIE III, Epidermoide y Adenocarcinoma) y el total de PAP informados en trans masculino, con fila total tomada del REM. El filtro de rango etario permite aislar un rango y actualiza la fila total para reflejar solo ese rango.
* **Sección H del análisis REM**: Presenta los resultados de VPH convencional y VPH Autotoma como encabezados agrupados, cada uno con los subencabezados VPH (-), VPH 16 (+), VPH 18 (+) y VPH AR* (+). Incluye también el VPH convencional informado en trans masculino, el total de exámenes de tamizaje priorizado y el VPH autotoma informado en trans masculino. La tabla conserva los rangos etarios y permite filtrar por rango, recalculando el total mostrado.
* **Secciones H.1 y H.2 del análisis REM**: Muestran los cuatro resultados bajo un único encabezado agrupado, **VPH informados**: VPH (-), VPH 16 (+), VPH 18 (+) y VPH AR* (+). Mantienen los indicadores complementarios del REM y permiten filtrar por rango etario, recalculando los totales.
* **RF-12 (Bitácora de Auditoría)**: Registro inmutable de cada acción (usuario, rol, módulo, fecha, hora, IP y detalle).
