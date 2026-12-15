@echo off
setlocal

set "PYTHONW=%~dp0.venv\Scripts\pythonw.exe"
set "APP_MAIN=%~dp0main.py"

if not exist "%PYTHONW%" (
    echo No se encontro el entorno virtual en "%~dp0.venv".
    echo Ejecuta la instalacion antes de abrir la aplicacion.
    pause
    exit /b 1
)

start "" "%PYTHONW%" "%APP_MAIN%"
exit /b 0
