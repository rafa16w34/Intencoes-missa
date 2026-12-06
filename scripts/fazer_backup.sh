#!/bin/bash
# Gera um backup manual imediato (.zip) do banco oficial
cd "$(dirname "$0")/.."
if [ -d "venv" ]; then
    source venv/bin/activate
fi
unset DJANGO_DB
python manage.py fazer_backup --motivo manual
