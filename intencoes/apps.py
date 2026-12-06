from django.apps import AppConfig
from django.db.backends.signals import connection_created


def configurar_pragmas_sqlite(sender, connection, **kwargs):
    """
    Configura SQLite com modo WAL (Write-Ahead Logging), foreign_keys
    e busy_timeout para maior resiliência contra quedas de energia e locks.
    """
    if connection.vendor != 'sqlite':
        return

    db_name = str(connection.settings_dict.get('NAME', ''))
    eh_memoria = (
        db_name == ':memory:'
        or 'mode=memory' in db_name
        or 'memorydb' in db_name
    )

    with connection.cursor() as cursor:
        cursor.execute('PRAGMA busy_timeout = 15000;')
        cursor.execute('PRAGMA foreign_keys = ON;')
        if not eh_memoria:
            cursor.execute('PRAGMA journal_mode = WAL;')
            cursor.execute('PRAGMA synchronous = NORMAL;')


class IntencoesConfig(AppConfig):
    default_auto_field = 'django.db.models.BigAutoField'
    name = 'intencoes'

    def ready(self):
        connection_created.connect(
            configurar_pragmas_sqlite,
            dispatch_uid='intencoes_sqlite_wal_pragmas',
        )
