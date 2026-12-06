#!/usr/bin/env python
"""
Inicializador local em produção com Waitress (compatível com Windows 7 / Python 3.8+ e Linux).
Mantém o servidor restrito a 127.0.0.1 por padrão, aplica migrations pendentes
e garante o backup diário automático do banco SQLite oficial.
"""

import argparse
import os
import sys
import threading
import webbrowser

import django
from django.core.management import call_command
from waitress import serve


def _agendar_abertura_navegador(url: str, atraso: float = 1.2) -> None:
    def _abrir():
        try:
            webbrowser.open(url)
        except Exception:
            pass

    timer = threading.Timer(atraso, _abrir)
    timer.daemon = True
    timer.start()


def main() -> int:
    parser = argparse.ArgumentParser(
        description='Inicia o Sistema de Intenções de Missa com Waitress.'
    )
    parser.add_argument(
        '--host',
        default=os.environ.get('DJANGO_HOST', '127.0.0.1'),
        help='Endereço de escuta (padrão: 127.0.0.1 - acesso apenas local).',
    )
    parser.add_argument(
        '--port',
        type=int,
        default=int(os.environ.get('DJANGO_PORT', '8000')),
        help='Porta HTTP local (padrão: 8000).',
    )
    parser.add_argument(
        '--threads',
        type=int,
        default=4,
        help='Número de threads do servidor Waitress (padrão: 4).',
    )
    parser.add_argument(
        '--abrir-navegador',
        action='store_true',
        help='Abre o navegador padrão automaticamente ao iniciar.',
    )
    parser.add_argument(
        '--sem-backup',
        action='store_true',
        help='Ignora a rotina automática de backup diário na subida.',
    )
    args = parser.parse_args()

    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'core.settings')
    django.setup()

    from django.conf import settings
    from core.wsgi import application
    from intencoes.backup_service import garantir_backup_diario
    from intencoes.permissoes import garantir_grupos_padrao

    call_command('migrate', interactive=False, verbosity=1)
    garantir_grupos_padrao()

    if not args.sem_backup:
        try:
            backup_path = garantir_backup_diario()
            if backup_path:
                print(f'[Backup] Snapshot diário garantido em: {backup_path}')
        except Exception as exc:
            print(f'[Aviso] Não foi possível executar o backup automático: {exc}', file=sys.stderr)

    db_nome = os.environ.get('DJANGO_DB', 'db.sqlite3')
    modo_label = 'MODO OFICIAL' if db_nome == 'db.sqlite3' else 'MODO DE TESTES'
    url = f'http://{args.host}:{args.port}'

    print('=' * 60)
    print(f'  Sistema de Intenções de Missa — {modo_label}')
    print(f'  Banco ativo : {db_nome}')
    print(f'  DEBUG       : {settings.DEBUG}')
    print(f'  Endereço    : {url}')
    print('  Para encerrar o servidor, pressione Ctrl+C.')
    print('=' * 60)

    if args.abrir_navegador:
        _agendar_abertura_navegador(url)

    serve(application, host=args.host, port=args.port, threads=args.threads)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
