from django.db import migrations


def reparar_columnas_perfilusuario(apps, schema_editor):
    """Completa columnas de 0002 cuando la migración quedó marcada como aplicada."""
    PerfilUsuario = apps.get_model('accounts', 'PerfilUsuario')
    existing = {
        column.name
        for column in schema_editor.connection.introspection.get_table_description(
            schema_editor.connection.cursor(),
            PerfilUsuario._meta.db_table,
        )
    }
    for field_name in ('intentos_fallidos_login', 'acceso_bloqueado'):
        field = PerfilUsuario._meta.get_field(field_name)
        if field.column not in existing:
            schema_editor.add_field(PerfilUsuario, field)


class Migration(migrations.Migration):
    dependencies = [('accounts', '0002_perfilusuario_acceso_bloqueado_and_more')]
    operations = [migrations.RunPython(reparar_columnas_perfilusuario, migrations.RunPython.noop)]
