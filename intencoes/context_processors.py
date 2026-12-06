import os
from .permissoes import eh_admin_sistema, obter_nome_exibicao, obter_perfil_usuario, pode_auditar


def database_context(request):
    """
    Disponibiliza informações do banco ativo e do operador autenticado em todos os templates.
    """
    db_name = os.environ.get('DJANGO_DB', 'db.sqlite3')
    is_test_mode = db_name != 'db.sqlite3'
    user = getattr(request, 'user', None)

    return {
        'DB_NAME': db_name,
        'IS_TEST_MODE': is_test_mode,
        'NOME_OPERADOR': obter_nome_exibicao(user) if user and user.is_authenticated else '',
        'PERFIL_OPERADOR': obter_perfil_usuario(user),
        'PODE_AUDITAR': pode_auditar(user),
        'EH_ADMIN_SISTEMA': eh_admin_sistema(user),
    }
