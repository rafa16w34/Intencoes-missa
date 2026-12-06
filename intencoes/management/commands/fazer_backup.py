from django.core.management.base import BaseCommand

from intencoes.backup_service import criar_backup_sqlite, listar_backups


class Command(BaseCommand):
    help = 'Gera um backup seguro (.zip) do banco de dados SQLite ou lista os backups existentes.'

    def add_arguments(self, parser):
        parser.add_argument(
            '--motivo',
            default='manual',
            help='Etiqueta de identificação do backup (padrão: manual).',
        )
        parser.add_argument(
            '--listar',
            action='store_true',
            help='Lista os backups disponíveis sem criar um novo.',
        )

    def handle(self, *args, **options):
        if options['listar']:
            backups = listar_backups()
            if not backups:
                self.stdout.write('Nenhum backup encontrado.')
                return
            for item in backups:
                kb = item['tamanho_bytes'] / 1024.0
                data_txt = item['modificado_em'].strftime('%d/%m/%Y %H:%M:%S')
                self.stdout.write(f"- {item['nome']} ({kb:.1f} KB) em {data_txt}")
            return

        caminho = criar_backup_sqlite(motivo=options['motivo'])
        self.stdout.write(self.style.SUCCESS(f'Backup criado com sucesso: {caminho}'))
