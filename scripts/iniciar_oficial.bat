@echo off
chcp 65001 > nul
cd /d "%~dp0.."
if exist venv\Scripts\activate.bat (
    call venv\Scripts\activate.bat
)
echo ==========================================
echo    INICIANDO SISTEMA NO BANCO OFICIAL
echo    Banco de dados: db.sqlite3
echo    Servidor local: http://127.0.0.1:8000
echo ==========================================
set DJANGO_DB=
set DJANGO_DEBUG=
python run_server.py --abrir-navegador
pause
