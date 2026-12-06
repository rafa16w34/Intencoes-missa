from functools import wraps
from django.contrib import messages
from django.contrib.auth.models import Group
from django.shortcuts import redirect

GRUPO_VOLUNTARIO = 'Voluntario'
GRUPO_SECRETARIA = 'Secretaria'
GRUPO_ADMIN = 'Administrador'

TODOS_OS_GRUPOS = (GRUPO_VOLUNTARIO, GRUPO_SECRETARIA, GRUPO_ADMIN)


def garantir_grupos_padrao():
    """Cria os 3 grupos de acesso no banco caso ainda não existam."""
    grupos = {}
    for nome in TODOS_OS_GRUPOS:
        grupo, _ = Group.objects.get_or_create(name=nome)
        grupos[nome] = grupo
    return grupos


def obter_nome_exibicao(user):
    """Retorna o nome completo do operador ou seu login (username)."""
    if not user or not getattr(user, 'is_authenticated', False):
        return 'Sistema / Legado'
    nome_completo = user.get_full_name().strip()
    return nome_completo if nome_completo else user.get_username()


def eh_admin_sistema(user):
    if not user or not user.is_authenticated:
        return False
    return user.is_superuser or user.groups.filter(name=GRUPO_ADMIN).exists()


def pode_auditar(user):
    if not user or not user.is_authenticated:
        return False
    if eh_admin_sistema(user):
        return True
    return user.groups.filter(name=GRUPO_SECRETARIA).exists()


def obter_perfil_usuario(user):
    """Retorna o rótulo amigável do perfil principal do usuário."""
    if not user or not user.is_authenticated:
        return ''
    if eh_admin_sistema(user):
        return 'Administrador'
    if user.groups.filter(name=GRUPO_SECRETARIA).exists():
        return 'Secretaria'
    return 'Voluntário'


def definir_perfil_usuario(user, perfil_escolhido):
    """Remove grupos antigos e vincula o usuário exclusivamente ao novo perfil."""
    garantir_grupos_padrao()
    user.groups.remove(*Group.objects.filter(name__in=TODOS_OS_GRUPOS))
    if perfil_escolhido in TODOS_OS_GRUPOS:
        grupo = Group.objects.get(name=perfil_escolhido)
        user.groups.add(grupo)
    user.is_staff = (perfil_escolhido == GRUPO_ADMIN) or user.is_superuser
    user.save()


def apenas_admin(view_func):
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if not eh_admin_sistema(request.user):
            messages.error(request, "Acesso restrito: apenas o Administrador pode acessar esta área.")
            return redirect('painel_missas')
        return view_func(request, *args, **kwargs)
    return _wrapped


def apenas_secretaria_ou_admin(view_func):
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if not pode_auditar(request.user):
            messages.error(request, "Acesso restrito à Secretaria e à Coordenação.")
            return redirect('painel_missas')
        return view_func(request, *args, **kwargs)
    return _wrapped
