@echo off
REM Installa l'ambiente Python del Gestionale (da eseguire una sola volta per PC).
REM L'ambiente virtuale viene creato FUORI da OneDrive per non sincronizzare migliaia di file.
cd /d "%~dp0"
set VENV=%USERPROFILE%\.venvs\gestionale
if not exist "%VENV%\Scripts\python.exe" (
    echo Creo l'ambiente virtuale in %VENV% ...
    py -3 -m venv "%VENV%" || python -m venv "%VENV%"
)
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip
"%VENV%\Scripts\python.exe" -m pip install -r requirements.txt
echo.
echo Installazione completata. Avvia l'app con Avvia_Gestionale.bat
pause
