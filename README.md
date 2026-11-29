# Automatización de Maquetación — Revista del Museo de Antropología (RMA)

Este paquete automatiza la generación simultánea del **PDF maquetado** (en formato **tradicional a 2 columnas** para el número actual o **moderno a 1 columna** para el próximo año), la **galería HTML5 para OJS** y el **archivo XML JATS 1.1 / SciELO SPS 1.9 completo y verificado**. Además, incorpora conversión no destructiva a **PDF/A-2b** mediante **Ghostscript** sin alterar el PDF base ni el núcleo de compilación.

---

## Arquitectura y módulos principales

Para mantener estable la maquetación base y sumar mejoras sin romper lo que ya funciona, el flujo separa el núcleo de compilación del post-proceso de archivo:

* **`maquetar_rma.py`:** motor principal de compilación del artículo. Genera los archivos base (incluido el `.pdf` común) dentro de `<carpeta_articulo>/salida/`. Se conserva como núcleo estable sin mezclar lógica de PDF/A en su interior.
* **`pdfa_rma.py`:** módulo independiente que convierte el PDF base a **PDF/A-2b** (`-dPDFA=2`) mediante Ghostscript y guarda `<nombre_base>_pdfa.pdf` dentro de `salida/`, conservando intacto el PDF original.
* **`app_gui.py`:** interfaz gráfica desde la cual se seleccionan artículos, se compila y se dispara la generación de PDF/A-2b en subproceso, mostrando el indicador de carga (ruedita) y los mensajes de estado.
* **`asistente.py`:** flujo asistido de preparación y configuración de artículos y metadatos.

---

## Instalación (una sola vez)

### Requisitos del sistema
* **Python 3.10+** (con entorno virtual `.venv`).
* **Ghostscript** instalado en el sistema (`gs` en Linux; `gswin64c.exe` / Ghostscript oficial en Windows).
* Dependencias del proyecto en `requirements.txt` y herramientas externas que utilice tu entorno de compilación.

### Linux / macOS
1. Ubicate en la carpeta del proyecto (por ejemplo `~/automatizacion_rma_ojs` o la ruta de tu clon local) y creá/activá el entorno virtual:
   ```bash
   python3 -m venv .venv
   .venv/bin/pip install --upgrade pip
   .venv/bin/pip install -r requirements.txt