@echo off
REM Inicia el sistema (Flask) en el servidor. Lo usa la tarea programada "Sistema Comersa" al encender el servidor.
REM Funciona desde cualquier carpeta: siempre se ubica en la carpeta del proyecto.
cd /d "%~dp0"
if not exist logs mkdir logs
echo ==== Inicio %date% %time% ==== >> logs\servidor.log

REM Python del entorno virtual del proyecto: .venv (el del servidor), o venv312 / venv si existieran
set "PY="
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"
if not defined PY if exist "%~dp0venv312\Scripts\python.exe" set "PY=%~dp0venv312\Scripts\python.exe"
if not defined PY if exist "%~dp0venv\Scripts\python.exe" set "PY=%~dp0venv\Scripts\python.exe"
if not defined PY (
    echo No se encontro el entorno virtual de Python .venv, venv312 o venv en %~dp0 >> logs\servidor.log
    exit /b 1
)

echo Usando %PY% >> logs\servidor.log
"%PY%" app.py >> logs\servidor.log 2>&1