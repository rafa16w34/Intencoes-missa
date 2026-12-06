#!/bin/bash
# Iniciar o sistema no Banco Oficial (Waitress local em 127.0.0.1:8000)
cd "$(dirname "$0")/.."
if [ -d "venv" ]; then
    source venv/bin/activate
fi
echo "=========================================="
echo "   INICIANDO SISTEMA NO BANCO OFICIAL"
echo "   Banco de dados: db.sqlite3"
echo "   Servidor local: http://127.0.0.1:8000"
echo "=========================================="
unset DJANGO_DB
unset DJANGO_DEBUG
python run_server.py
