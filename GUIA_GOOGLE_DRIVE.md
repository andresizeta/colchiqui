# Guía Rápida: Trabajo Híbrido (Local / Google Drive) en Colchiqui

Cómo configurar Colchiqui en otra computadora o iniciar un nuevo número de la revista usando Google Drive.

## 1. Configuración en una computadora nueva (por única vez)

1. Clonar o actualizar el repositorio:
   - Si es nuevo: `git clone https://github.com/andresizeta/colchiqui.git && cd colchiqui`
   - Si ya existe: `git pull`
2. Instalar entorno virtual y dependencias:
   - `python3 -m venv .venv`
   - `.venv/bin/pip install -r requirements.txt`
   - `.venv/bin/pip install google-auth requests`
3. Copiar la clave privada `credenciales_sheets.json` (NO está en GitHub) a la raíz del proyecto (`colchiqui/credenciales_sheets.json`). Cuenta asociada: `colchiqui-bot@colchiqui-rma.iam.gserviceaccount.com`.
4. En Linux, crear el lanzador de escritorio: `bash instalar_lanzador.sh`.

## 2. Iniciar un nuevo número en Google Drive

1. Crear la carpeta madre del número en Google Drive (ej. `RMA v20n1`) con las subcarpetas de cada artículo adentro.
2. Compartir esa carpeta madre con `colchiqui-bot@colchiqui-rma.iam.gserviceaccount.com` como **Editor**.
3. Copiar la URL de la carpeta madre, abrir Colchiqui, cambiar el selector a **Google Drive**, pegar la URL y hacer clic en **Sincronizar carpetas**.
4. Opcional al cambiar de número: borrar la carpeta local `drive_cache/` para limpiar archivos cacheados del número anterior.

## 3. Flujo de trabajo diario

- **Al abrir un artículo:** descarga solo los archivos nuevos o modificados desde Drive a `drive_cache/<carpeta>/` (convirtiendo Google Docs a `.docx` automáticamente) y activa `.colchiqui.lock` (expira a los 20 min) para evitar ediciones simultáneas.
- **Al compilar:** genera las galeradas en `drive_cache/<carpeta>/salida/` y sube automáticamente `salida/` y los `.yaml` actualizados a Google Drive, liberando el candado.
