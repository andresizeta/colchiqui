@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY_CMD=python"
where python >nul 2>&1 || set "PY_CMD=py -3"

echo Creando entorno virtual Python para RMA...
%PY_CMD% -m venv .venv
if errorlevel 1 (
    echo [ERROR] No se pudo crear el entorno virtual. Verifica tener Python 3 instalado.
    pause
    exit /b 1
)

call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
if exist requirements.txt (
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [ERROR] Fallo la instalacion de dependencias desde requirements.txt.
        pause
        exit /b 1
    )
) else (
    echo [AVISO] No se encontro requirements.txt; instalando nicegui y pyyaml...
    pip install nicegui pyyaml
)

echo.
echo Instalacion completada.
echo - Para abrir la interfaz grafica: ejecuta abrir_gui_windows.bat
echo - Para probar el articulo 4812: .venv\Scripts\python maquetar_rma.py ejemplo_ojs 4812
echo - Para probar la paginacion consecutiva de un fasciculo: .venv\Scripts\python maquetar_fasciculo.py ejemplo_fasciculo
pause