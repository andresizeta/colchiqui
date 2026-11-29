@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Primero ejecuta instalar_windows.bat para crear el entorno virtual.
    pause
    exit /b 1
)

start "" "http://localhost:8080"
.venv\Scripts\python.exe app_gui.py
pause