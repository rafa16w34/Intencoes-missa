import json
import os
import re
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Union

import django
from django.conf import settings


def _obter_caminho_banco_padrao() -> Path:
    db_name = settings.DATABASES['default']['NAME']
    return Path(db_name)


def _obter_pasta_backups_padrao() -> Path:
    return Path(getattr(settings, 'BACKUP_DIR', Path(settings.BASE_DIR) / 'backups'))


def _rotacionar_backups(pasta_backups: Path, max_backups: int) -> None:
    if max_backups <= 0:
        return
    arquivos = sorted(
        pasta_backups.glob('backup_intencoes_*.zip'),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for antigo in arquivos[max_backups:]:
        try:
            antigo.unlink()
        except OSError:
            pass


def criar_backup_sqlite(
    origem_path: Optional[Union[str, Path]] = None,
    destino_dir: Optional[Union[str, Path]] = None,
    motivo: str = 'manual',
    max_backups: Optional[int] = None,
) -> Path:
    """
    Cria um snapshot íntegro do banco SQLite utilizando sqlite3.Connection.backup()
    (seguro mesmo com WAL ativo) e compacta em .zip com metadata.json.
    """
    origem = Path(origem_path) if origem_path else _obter_caminho_banco_padrao()
    if not origem.exists():
        raise FileNotFoundError(f'Banco de dados não encontrado em: {origem}')

    pasta_destino = Path(destino_dir) if destino_dir else _obter_pasta_backups_padrao()
    pasta_destino.mkdir(parents=True, exist_ok=True)

    motivo_limpo = re.sub(r'[^a-zA-Z0-9_-]+', '_', (motivo or 'manual')).strip('_') or 'manual'
    agora = datetime.now()
    timestamp = agora.strftime('%Y%m%d_%H%M%S')

    nome_zip = f'backup_intencoes_{timestamp}_{motivo_limpo}.zip'
    caminho_zip = pasta_destino / nome_zip
    contador = 1
    while caminho_zip.exists():
        nome_zip = f'backup_intencoes_{timestamp}_{motivo_limpo}_{contador}.zip'
        caminho_zip = pasta_destino / nome_zip
        contador += 1

    with tempfile.TemporaryDirectory() as temp_dir:
        snapshot_path = Path(temp_dir) / origem.name

        origem_conn = sqlite3.connect(str(origem), timeout=15)
        destino_conn = sqlite3.connect(str(snapshot_path))
        try:
            origem_conn.backup(destino_conn)
        finally:
            destino_conn.close()
            origem_conn.close()

        metadata = {
            'criado_em': agora.isoformat(timespec='seconds'),
            'banco_origem': origem.name,
            'motivo': motivo_limpo,
            'django_versao': django.get_version(),
        }

        with zipfile.ZipFile(str(caminho_zip), 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(str(snapshot_path), arcname=origem.name)
            zf.writestr('metadata.json', json.dumps(metadata, ensure_ascii=False, indent=2))

    limite = (
        max_backups
        if max_backups is not None
        else int(getattr(settings, 'BACKUP_RETENTION_COUNT', 30))
    )
    _rotacionar_backups(pasta_destino, limite)
    return caminho_zip


def garantir_backup_diario(
    origem_path: Optional[Union[str, Path]] = None,
    destino_dir: Optional[Union[str, Path]] = None,
) -> Optional[Path]:
    """
    Garante ao menos 1 backup automático por dia do banco oficial.
    Em modo de testes (DJANGO_DB != 'db.sqlite3') sem origem explícita, não gera backup.
    """
    if origem_path is None and os.environ.get('DJANGO_DB', 'db.sqlite3') != 'db.sqlite3':
        return None

    origem = Path(origem_path) if origem_path else _obter_caminho_banco_padrao()
    if not origem.exists():
        return None

    pasta_destino = Path(destino_dir) if destino_dir else _obter_pasta_backups_padrao()
    pasta_destino.mkdir(parents=True, exist_ok=True)

    hoje_prefixo = f"backup_intencoes_{datetime.now().strftime('%Y%m%d')}_"
    existentes_hoje = sorted(pasta_destino.glob(f'{hoje_prefixo}*.zip'))
    if existentes_hoje:
        return existentes_hoje[-1]

    return criar_backup_sqlite(
        origem_path=origem,
        destino_dir=pasta_destino,
        motivo='diario',
    )


def listar_backups(destino_dir: Optional[Union[str, Path]] = None) -> List[Dict[str, object]]:
    """Lista os arquivos de backup .zip ordenados do mais recente para o mais antigo."""
    pasta_destino = Path(destino_dir) if destino_dir else _obter_pasta_backups_padrao()
    if not pasta_destino.exists():
        return []

    arquivos = sorted(
        pasta_destino.glob('backup_intencoes_*.zip'),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )

    resultado: List[Dict[str, object]] = []
    for arq in arquivos:
        stat = arq.stat()
        resultado.append({
            'nome': arq.name,
            'caminho': str(arq),
            'tamanho_bytes': stat.st_size,
            'modificado_em': datetime.fromtimestamp(stat.st_mtime),
        })
    return resultado
