import os
from decimal import Decimal
import openpyxl
from django.core.management.base import BaseCommand
from django.contrib.auth.models import User
from django.conf import settings
from accounts.models import PerfilUsuario
from metas.models import ProgramaSalud, MetaSanitaria, IndicadorMeta, MapeoCeldaREM
from rem_loader.models import ArchivoREM, RegistroMedicionREM
from auditoria.models import RegistroAuditoria

class Command(BaseCommand):
    help = 'Poblar la base de datos con programas, metas sanitarias, usuarios de prueba y datos históricos del CESFAM Santa Rosa'

    def handle(self, *args, **kwargs):
        self.stdout.write(self.style.MIGRATE_HEADING("Iniciando carga de datos iniciales del CESFAM Santa Rosa..."))

        # 1. PROGRAMAS DE SALUD
        progs_data = [
            {'codigo': 'PSC', 'nombre': 'Programa de Salud Cardiovascular', 'descripcion': 'Control y seguimiento de hipertensión, diabetes y dislipidemia', 'es_transversal': False},
            {'codigo': 'PI', 'nombre': 'Programa Infantil (Chile Crece Contigo)', 'descripcion': 'Control de salud de niños y niñas de 0 a 9 años, evaluación DSM', 'es_transversal': False},
            {'codigo': 'SM', 'nombre': 'Programa de Salud Mental', 'descripcion': 'Atención psicológica, social y médica en salud mental', 'es_transversal': False},
            {'codigo': 'ODONT', 'nombre': 'Programa Odontológico Integral', 'descripcion': 'Atención dental en niños, embarazadas y adultos mayores', 'es_transversal': False},
            {'codigo': 'TRANS', 'nombre': 'Gestión de Calidad y Satisfacción Usuaria', 'descripcion': 'Trato al usuario, reclamos OIRS y satisfacción usuaria transversal', 'es_transversal': True},
        ]

        programas_map = {}
        for p_info in progs_data:
            prog, _ = ProgramaSalud.objects.get_or_create(
                codigo=p_info['codigo'],
                defaults={
                    'nombre': p_info['nombre'],
                    'descripcion': p_info['descripcion'],
                    'es_transversal': p_info['es_transversal'],
                    'activo': True
                }
            )
            programas_map[p_info['codigo']] = prog
        self.stdout.write(self.style.SUCCESS("[OK] Programas de salud registrados."))

        # 2. USUARIOS Y ROLES (RBAC)
        usuarios_data = [
            {
                'username': 'admin', 'first_name': 'Carlos', 'last_name': 'Mendoza', 'email': 'admin.cesfam@temuco.cl',
                'rol': 'GESTOR_INFORMACION', 'rut': '14.582.314-8', 'is_staff': True, 'is_superuser': True, 'prog': None
            },
            {
                'username': 'directora', 'first_name': 'Dra. Patricia', 'last_name': 'Valenzuela', 'email': 'directora.santarosa@temuco.cl',
                'rol': 'DIRECTORA', 'rut': '12.874.195-2', 'is_staff': False, 'is_superuser': False, 'prog': None
            },
            {
                'username': 'subdireccion', 'first_name': 'Rodrigo', 'last_name': 'Garrido', 'email': 'subdireccion.santarosa@temuco.cl',
                'rol': 'SUBDIRECCION', 'rut': '15.932.401-K', 'is_staff': False, 'is_superuser': False, 'prog': None
            },
            {
                'username': 'jefe_cardio', 'first_name': 'Dra. Marcela', 'last_name': 'Soto', 'email': 'cardiovascular@temuco.cl',
                'rol': 'JEFE_PROGRAMA', 'rut': '16.741.852-3', 'is_staff': False, 'is_superuser': False, 'prog': 'PSC'
            },
            {
                'username': 'jefe_infantil', 'first_name': 'Enf. Juan', 'last_name': 'Reyes', 'email': 'infantil@temuco.cl',
                'rol': 'JEFE_PROGRAMA', 'rut': '17.369.258-1', 'is_staff': False, 'is_superuser': False, 'prog': 'PI'
            },
        ]

        for u_info in usuarios_data:
            user, created = User.objects.get_or_create(
                username=u_info['username'],
                defaults={
                    'first_name': u_info['first_name'],
                    'last_name': u_info['last_name'],
                    'email': u_info['email'],
                    'is_staff': u_info['is_staff'],
                    'is_superuser': u_info['is_superuser'],
                }
            )
            user.set_password('cesfam2026!')
            user.save()

            perfil, _ = PerfilUsuario.objects.get_or_create(user=user)
            perfil.rol = u_info['rol']
            perfil.rut = u_info['rut']
            perfil.programa_asignado = programas_map.get(u_info['prog'])
            perfil.save()
        self.stdout.write(self.style.SUCCESS("[OK] Usuarios de prueba creados (Clave general: cesfam2026!)."))

        # 3. METAS SANITARIAS E INDICADORES (Ley 19.813)
        metas_config = [
            {
                'codigo': 'META-01',
                'nombre': 'Cobertura Efectiva de Tratamiento en Personas con Diabetes Mellitus Tipo 2 (HbA1c < 7%)',
                'prog': 'PSC',
                'ano': 2026,
                'ponderacion': Decimal('20.00'),
                'meta_esperada': Decimal('80.00'),
                'indicadores': [
                    {
                        'codigo': 'IND-01',
                        'nombre': 'Porcentaje de personas con DM2 compensadas',
                        'tipo_formula': 'PORCENTAJE',
                        'hoja': 'REM-A03',
                        'num': 'F15',
                        'denom': 'F30',
                        'etq_num': 'Personas con HbA1c menor a 7% en último control',
                        'etq_den': 'Total de personas con DM2 bajo control'
                    }
                ]
            },
            {
                'codigo': 'META-02',
                'nombre': 'Control de Personas con Hipertensión Arterial (Presión Arterial < 140/90 mmHg)',
                'prog': 'PSC',
                'ano': 2026,
                'ponderacion': Decimal('20.00'),
                'meta_esperada': Decimal('75.00'),
                'indicadores': [
                    {
                        'codigo': 'IND-02',
                        'nombre': 'Porcentaje de hipertensos con PA controlada',
                        'tipo_formula': 'PORCENTAJE',
                        'hoja': 'REM-A03',
                        'num': 'F18',
                        'denom': 'F35',
                        'etq_num': 'Personas con PA menor a 140/90',
                        'etq_den': 'Total de hipertensos bajo control en PSC'
                    }
                ]
            },
            {
                'codigo': 'META-03',
                'nombre': 'Cobertura de Evaluación del Desarrollo Psicomotor (DSM) en niños y niñas de 12 a 23 meses',
                'prog': 'PI',
                'ano': 2026,
                'ponderacion': Decimal('20.00'),
                'meta_esperada': Decimal('90.00'),
                'indicadores': [
                    {
                        'codigo': 'IND-03',
                        'nombre': 'Evaluación de DSM al día en rango 12-23 meses',
                        'tipo_formula': 'PORCENTAJE',
                        'hoja': 'REM-A01',
                        'num': 'D12',
                        'denom': 'D24',
                        'etq_num': 'Niños de 12 a 23 meses con DSM normal o recuperado',
                        'etq_den': 'Población infantil inscrita de 12 a 23 meses'
                    }
                ]
            },
            {
                'codigo': 'META-04',
                'nombre': 'Alta Odontológica Total en Niños y Niñas de 6 años',
                'prog': 'ODONT',
                'ano': 2026,
                'ponderacion': Decimal('20.00'),
                'meta_esperada': Decimal('85.00'),
                'indicadores': [
                    {
                        'codigo': 'IND-04',
                        'nombre': 'Porcentaje de altas odontológicas en cohorte 6 años',
                        'tipo_formula': 'PORCENTAJE',
                        'hoja': 'REM-A05',
                        'num': 'C10',
                        'denom': 'C20',
                        'etq_num': 'Niños de 6 años dados de alta odontológica',
                        'etq_den': 'Niños de 6 años ingresados al programa'
                    }
                ]
            },
            {
                'codigo': 'META-05',
                'nombre': 'Cumplimiento del Plan de Mejora en Trato al Usuario y Satisfacción Usuaria',
                'prog': 'TRANS',
                'ano': 2026,
                'ponderacion': Decimal('20.00'),
                'meta_esperada': Decimal('95.00'),
                'indicadores': [
                    {
                        'codigo': 'IND-05',
                        'nombre': 'Porcentaje de satisfacción usuaria encuesta anual',
                        'tipo_formula': 'PORCENTAJE',
                        'hoja': 'REM-A09',
                        'num': 'E14',
                        'denom': 'E25',
                        'etq_num': 'Respuestas positivas en encuesta de trato',
                        'etq_den': 'Total de personas encuestadas'
                    }
                ]
            },
        ]

        indicadores_creados = []
        for m_data in metas_config:
            meta, _ = MetaSanitaria.objects.get_or_create(
                codigo=m_data['codigo'],
                defaults={
                    'nombre': m_data['nombre'],
                    'programa': programas_map[m_data['prog']],
                    'ano_vigencia': m_data['ano'],
                    'ponderacion': m_data['ponderacion'],
                    'meta_esperada': m_data['meta_esperada'],
                    'unidad_medida': '%',
                    'activo': True
                }
            )

            for ind_data in m_data['indicadores']:
                ind, _ = IndicadorMeta.objects.get_or_create(
                    codigo=ind_data['codigo'],
                    defaults={
                        'meta': meta,
                        'nombre': ind_data['nombre'],
                        'tipo_formula': ind_data['tipo_formula'],
                        'descripcion_calculo': f"Fórmula: (Numerador celda {ind_data['num']} / Denominador celda {ind_data['denom']}) * 100",
                        'activo': True
                    }
                )
                indicadores_creados.append((ind, ind_data))

                # Mapeo de celdas dinámico
                MapeoCeldaREM.objects.get_or_create(
                    indicador=ind,
                    ano=2026,
                    defaults={
                        'nombre_hoja': ind_data['hoja'],
                        'celda_numerador': ind_data['num'],
                        'etiqueta_numerador': ind_data['etq_num'],
                        'celda_denominador': ind_data['denom'],
                        'etiqueta_denominador': ind_data['etq_den'],
                        'mes_desde': 1,
                        'mes_hasta': 12,
                        'observacion': 'Mapeo oficial MINSAL 2026',
                        'activo': True
                    }
                )
        self.stdout.write(self.style.SUCCESS("[OK] Metas sanitarias, indicadores y mapeo de celdas configurados."))

        # 4. HISTORIAL DE MEDICIONES REALISTAS (2024, 2025, 2026)
        user_admin = User.objects.get(username='admin')
        archivo_base, _ = ArchivoREM.objects.get_or_create(
            ano=2026,
            mes=3,
            defaults={
                'archivo': 'Planilla_REM_Ejemplo_Marzo_2026.xlsx',
                'nombre_original': 'REM_Consolidado_Marzo_2026_SantaRosa.xlsx',
                'serie': 'REM Consolidado Municipal',
                'subido_por': user_admin,
                'procesado': True,
                'total_indicadores_calculados': len(indicadores_creados),
                'log_procesamiento': 'Carga inicial consolidada de datos históricos exitosa.'
            }
        )

        # Generar mediciones para 2024, 2025 y meses 1, 2, 3 de 2026
        valores_simulados = {
            'IND-01': {'meta': Decimal('80.00'), '2024': Decimal('72.50'), '2025': Decimal('77.00'), 'm1': Decimal('78.20'), 'm2': Decimal('81.50'), 'm3': Decimal('83.40')},
            'IND-02': {'meta': Decimal('75.00'), '2024': Decimal('68.00'), '2025': Decimal('71.40'), 'm1': Decimal('73.10'), 'm2': Decimal('74.80'), 'm3': Decimal('76.20')},
            'IND-03': {'meta': Decimal('90.00'), '2024': Decimal('85.00'), '2025': Decimal('88.20'), 'm1': Decimal('89.50'), 'm2': Decimal('91.00'), 'm3': Decimal('92.80')},
            'IND-04': {'meta': Decimal('85.00'), '2024': Decimal('79.00'), '2025': Decimal('82.50'), 'm1': Decimal('81.20'), 'm2': Decimal('83.00'), 'm3': Decimal('84.10')},
            'IND-05': {'meta': Decimal('95.00'), '2024': Decimal('91.00'), '2025': Decimal('93.80'), 'm1': Decimal('94.00'), 'm2': Decimal('95.50'), 'm3': Decimal('96.20')},
        }

        for ind, ind_data in indicadores_creados:
            sim = valores_simulados[ind.codigo]
            meta_val = sim['meta']

            # Años anteriores (2024 y 2025 mes a mes)
            for ano_hist in [2024, 2025]:
                base_val = sim[str(ano_hist)]
                for m_idx in range(1, 13):
                    # Pequeña variación mensual
                    val_mes = base_val + Decimal(str((m_idx - 6) * 0.4))
                    val_mes = round(val_mes, 2)
                    cumplida = val_mes >= meta_val
                    en_riesgo = (not cumplida) and (val_mes >= meta_val * Decimal('0.85'))
                    pct_cump = round((val_mes / meta_val) * Decimal('100.00'), 2)

                    num = Decimal('800') * (val_mes / Decimal('100'))
                    den = Decimal('800')

                    RegistroMedicionREM.objects.update_or_create(
                        indicador=ind,
                        ano=ano_hist,
                        mes=m_idx,
                        defaults={
                            'archivo_rem': archivo_base,
                            'valor_numerador': num,
                            'valor_denominador': den,
                            'resultado_calculado': val_mes,
                            'meta_esperada': meta_val,
                            'porcentaje_cumplimiento': pct_cump,
                            'cumplida': cumplida,
                            'en_riesgo': en_riesgo,
                        }
                    )

            # Año 2026: meses 1, 2, 3
            m_valores = [sim['m1'], sim['m2'], sim['m3']]
            for idx_m, res_m in enumerate(m_valores, 1):
                cumplida = res_m >= meta_val
                en_riesgo = (not cumplida) and (res_m >= meta_val * Decimal('0.85'))
                pct_cump = round((res_m / meta_val) * Decimal('100.00'), 2)
                num = Decimal('850') * (res_m / Decimal('100'))
                den = Decimal('850')

                RegistroMedicionREM.objects.update_or_create(
                    indicador=ind,
                    ano=2026,
                    mes=idx_m,
                    defaults={
                        'archivo_rem': archivo_base,
                        'valor_numerador': num,
                        'valor_denominador': den,
                        'resultado_calculado': res_m,
                        'meta_esperada': meta_val,
                        'porcentaje_cumplimiento': pct_cump,
                        'cumplida': cumplida,
                        'en_riesgo': en_riesgo,
                    }
                )

        self.stdout.write(self.style.SUCCESS("[OK] Mediciones historicas pobladas para analisis y graficos."))

        # 5. CREAR ARCHIVO EXCEL DE EJEMPLO PARA SUBIDAS DEL USUARIO
        wb_sample = openpyxl.Workbook()
        # Eliminar hoja por defecto
        ws_default = wb_sample.active

        # Hojas requeridas por los mapeos
        hojas = ['REM-A01', 'REM-A03', 'REM-A05', 'REM-A09']
        for idx, h_name in enumerate(hojas):
            if idx == 0:
                ws = ws_default
                ws.title = h_name
            else:
                ws = wb_sample.create_sheet(title=h_name)

            ws['A1'] = f"MINISTERIO DE SALUD - REPORTE ESTADÍSTICO MENSUAL ({h_name})"
            ws['A2'] = "ESTABLECIMIENTO: CESFAM SANTA ROSA, TEMUCO"

        # Llenar celdas exactas según mapeo
        # IND-01: Hoja REM-A03, Num F15=709, Denom F30=850 => 83.41%
        ws_a03 = wb_sample['REM-A03']
        ws_a03['E15'] = "Personas DM2 compensadas (HbA1c < 7%)"
        ws_a03['F15'] = 709
        ws_a03['E30'] = "Total personas DM2 bajo control"
        ws_a03['F30'] = 850

        # IND-02: Hoja REM-A03, Num F18=1143, Denom F35=1500 => 76.20%
        ws_a03['E18'] = "Personas HTA compensadas (PA < 140/90)"
        ws_a03['F18'] = 1143
        ws_a03['E35'] = "Total personas HTA bajo control"
        ws_a03['F35'] = 1500

        # IND-03: Hoja REM-A01, Num D12=371, Denom D24=400 => 92.75%
        ws_a01 = wb_sample['REM-A01']
        ws_a01['C12'] = "Niños 12-23m DSM normal"
        ws_a01['D12'] = 371
        ws_a01['C24'] = "Población inscrita 12-23m"
        ws_a01['D24'] = 400

        # IND-04: Hoja REM-A05, Num C10=252, Denom C20=300 => 84.00%
        ws_a05 = wb_sample['REM-A05']
        ws_a05['B10'] = "Altas odontológicas 6 años"
        ws_a05['C10'] = 252
        ws_a05['B20'] = "Ingresos odontológicos 6 años"
        ws_a05['C20'] = 300

        # IND-05: Hoja REM-A09, Num E14=481, Denom E25=500 => 96.20%
        ws_a09 = wb_sample['REM-A09']
        ws_a09['D14'] = "Evaluación positiva trato usuario"
        ws_a09['E14'] = 481
        ws_a09['D25'] = "Total usuarios encuestados"
        ws_a09['E25'] = 500

        sample_path = os.path.join(settings.BASE_DIR, 'media', 'Planilla_REM_Ejemplo_Marzo_2026.xlsx')
        wb_sample.save(sample_path)
        self.stdout.write(self.style.SUCCESS(f"[OK] Planilla Excel de prueba creada en: {sample_path}"))

        # 6. REGISTRO INICIAL DE AUDITORÍA
        RegistroAuditoria.objects.create(
            usuario=user_admin,
            nombre_usuario=user_admin.username,
            rol_usuario="Gestor de Información (Administrador)",
            accion="GESTION_USUARIOS",
            modulo="Inicialización",
            descripcion="Inicialización del sistema con programas, metas sanitarias Ley 19.813 y datos históricos.",
            ip_origen="127.0.0.1"
        )
        self.stdout.write(self.style.SUCCESS("[OK] Auditoria inicial registrada."))
        self.stdout.write(self.style.SUCCESS("\nBase de datos lista y operativa para el CESFAM Santa Rosa!"))
