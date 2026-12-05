@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=C:\Python315\python.exe"

if not exist "%PYTHON%" (
    echo Python non trovato: %PYTHON%
    echo Modifica il percorso di Python in questo file .bat.
    pause
    exit /b 1
)

"%PYTHON%" -m pip --version >nul 2>&1
if errorlevel 1 (
    echo pip non disponibile. Provo ad abilitarlo...
    "%PYTHON%" -m ensurepip --upgrade
    if errorlevel 1 goto :error
)

echo Verifica e installazione delle dipendenze...
"%PYTHON%" -m pip install -e .
if errorlevel 1 goto :error

"%PYTHON%" "%~dp0main.py" %*
exit /b %errorlevel%

:error
echo.
echo Si e' verificato un errore durante la preparazione o l'avvio.
pause
exit /b 1
