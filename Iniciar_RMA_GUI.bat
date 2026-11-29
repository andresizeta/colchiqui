@echo off
cd /d C:\automatizacion_rma_ojs
set "PATH=C:\msys64\mingw64\bin;%PATH%"
.venv\Scripts\python.exe -u app_gui.py
pause