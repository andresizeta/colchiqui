# Guía Rápida: Trabajo Híbrido (Local / Google Drive) en Colchiqui

Cómo configurar Colchiqui en otra computadora (Linux o Windows) y operar con Google Drive como fuente única de archivos.

---

## 1. Instalación por única vez en una computadora nueva

### A. Clonar o actualizar el repositorio
- **Si es una máquina nueva:**
  `git clone https://github.com/andresizeta/colchiqui.git`
  `cd colchiqui`
- **Si ya estaba clonado:**
  `git pull`

### B. Crear el entorno virtual e instalar dependencias
- **En Windows (PowerShell o CMD):**
  `python -m venv .venv`
  `.venv\Scripts\pip install -r requirements.txt`
  `.venv\Scripts\pip install google-auth requests`
- **En Linux:**
  `python3 -m venv .venv`
  `.venv/bin/pip install -r requirements.txt`
  `.venv/bin/pip install google-auth requests`

### C. Copiar la clave privada de Google Cloud (NO está en GitHub)
- Copiar `credenciales_sheets.json` desde tu respaldo privado a la raíz de `colchiqui/` (`colchiqui/credenciales_sheets.json`).
- Correo de la cuenta de servicio asociada: `colchiqui-bot@colchiqui-rma.iam.gserviceaccount.com`.

### D. Arrancar la aplicación
- **En Windows:** `.venv\Scripts\python app_gui.py`
- **En Linux:** `./lanzar_colchiqui.sh` (o `bash instalar_lanzador.sh` para crear el acceso directo en el escritorio).

---

## 2. Iniciar un número nuevo en Google Drive

1. Crear la carpeta madre del número en Google Drive (ej. `RMA v20n1`) con las subcarpetas de cada artículo adentro.
2. Hacer clic derecho sobre la carpeta madre -> **Compartir** -> agregar:
   `colchiqui-bot@colchiqui-rma.iam.gserviceaccount.com` con permiso **Lector**.
3. Copiar la URL de la carpeta madre, abrir Colchiqui, cambiar el selector superior izquierdo a **Google Drive**, pegar la URL y tocar **Sincronizar carpetas**.
4. Opcional al cambiar de número: borrar la carpeta local `drive_cache/` para limpiar archivos del número anterior.

---

## 3. Flujo diario de trabajo

- **Google Drive (fuente única):** los editores cargan y corrigen manuscritos (`.docx` o Google Docs), figuras y tablas en Drive.
- **Descarga espejo (`drive_cache/`):** al seleccionar un artículo en Colchiqui, descarga automáticamente los archivos nuevos o modificados (convirtiendo Google Docs a `.docx`).
- **Maquetación local (`salida/`):** compila las galeradas localmente en `drive_cache/<carpeta>/salida/` para revisión o subida manual a Drive.
- **Modo Local:** disponible en cualquier momento para pruebas aisladas sin tocar Drive.
