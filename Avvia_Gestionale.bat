@echo off
REM Avvia il Gestionale come un'app (finestra dedicata, senza finestra nera).
REM Normalmente basta il collegamento "Gestionale" nel menu Start o sul desktop.
cd /d "%~dp0"
set VENV=%USERPROFILE%\.venvs\gestionale
if not exist "%VENV%\Scripts\pythonw.exe" (
    echo Ambiente non trovato: esegui prima Installa.bat
    pause
    exit /b 1
)
start "" "%VENV%\Scripts\pythonw.exe" "%~dp0Gestionale.pyw"
exit /b 0
