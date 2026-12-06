@echo off
chcp 65001 > nul
cd /d "%~dp0.."
if exist venv\Scripts\activate.bat (
    call venv\Scripts\activate.bat
)
echo ==========================================
echo    GERANDO BACKUP MANUAL DO BANCO OFICIAL
echo ==========================================
set DJANGO_DB=
python manage.py fazer_backup --motivo manual
pause
