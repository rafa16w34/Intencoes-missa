@echo off
chcp 65001 > nul
setlocal

for %%I in ("%~dp0..") do set "RAIZ=%%~fI"
set "ALVO=%RAIZ%\iniciar.bat"
set "ICONE=%RAIZ%\static\img\icone_intencoes.ico"

if not exist "%ALVO%" (
    echo [ERRO] Nao foi possivel encontrar: %ALVO%
    pause
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$ws = New-Object -ComObject WScript.Shell; " ^
    "$desktop = [Environment]::GetFolderPath('Desktop'); " ^
    "$lnk = $ws.CreateShortcut((Join-Path $desktop 'Intenções de Missa.lnk')); " ^
    "$lnk.TargetPath = '%ALVO%'; " ^
    "$lnk.WorkingDirectory = '%RAIZ%'; " ^
    "if (Test-Path '%ICONE%') { $lnk.IconLocation = '%ICONE%,0' }; " ^
    "$lnk.Description = 'Sistema de Intenções de Missa - Catedral Divino Espírito Santo'; " ^
    "$lnk.Save()"

if errorlevel 1 (
    echo [ERRO] Falha ao criar o atalho na Area de Trabalho.
    pause
    exit /b 1
)

echo Atalho "Intenções de Missa" criado na Area de Trabalho com sucesso!
pause
