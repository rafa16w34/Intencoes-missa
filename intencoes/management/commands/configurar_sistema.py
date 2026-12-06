import getpass
from django.contrib.auth import get_user_model
from django.core.management.base import BaseCommand

from intencoes.permissoes import GRUPO_ADMIN, definir_perfil_usuario, garantir_grupos_padrao

User = get_user_model()


class Command(BaseCommand):
    help = 'Cria os perfis padrão (Voluntario, Secretaria, Administrador) e opcionalmente cria uma conta Admin.'

    def add_arguments(self, parser):
        parser.add_argument('--criar-admin', dest='username', help='Username do Administrador inicial.')
        parser.add_argument('--nome', default='Administrador Paroquial', help='Nome completo do Admin.')
        parser.add_argument('--senha', default='', help='Senha inicial (se omitida, será solicitada no terminal).')

    def handle(self, *args, **options):
        grupos = garantir_grupos_padrao()
        self.stdout.write(self.style.SUCCESS(
            f"Grupos verificados/criados: {', '.join(grupos.keys())}"
        ))

        username = (options.get('username') or '').strip().lower()
        if not username:
            return

        senha = options.get('senha') or getpass.getpass(f"Digite a senha para '{username}': ")
        partes = options['nome'].strip().split(' ', 1)
        first_name = partes[0]
        last_name = partes[1] if len(partes) > 1 else ''

        user, criado = User.objects.get_or_create(
            username=username,
            defaults={
                'first_name': first_name,
                'last_name': last_name,
                'is_active': True,
                'is_superuser': True,
                'is_staff': True,
            },
        )
        user.first_name = first_name
        user.last_name = last_name
        user.is_superuser = True
        user.is_staff = True
        user.is_active = True
        user.set_password(senha)
        user.save()
        definir_perfil_usuario(user, GRUPO_ADMIN)

        acao = "criado" if criado else "atualizado"
        self.stdout.write(self.style.SUCCESS(f"Administrador '{username}' {acao} com sucesso!"))
