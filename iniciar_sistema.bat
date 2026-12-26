@echo off
REM Inicia el sistema (Flask) en el servidor. Lo usa la tarea programada «Sistema Comersa» al encender el servidor.
REM Funciona desde cualquier carpeta: siempre se ubica en la carpeta del proyecto.
cd /d "%~dp0"
if not exist logs mkdir logs
echo ==== Inicio %date% %time% ==== >> logs\servidor.log
"%~dp0venv312\Scripts\python.exe" app.py >> logs\servidor.log 2>&1
