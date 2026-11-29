#!/usr/bin/env bash
set -e

DIR_PROYECTO="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
RUTA_PYTHON="$DIR_PROYECTO/.venv/bin/python"
RUTA_APP="$DIR_PROYECTO/app_gui.py"
RUTA_ICONO="$DIR_PROYECTO/assets/logo_rma.png"
DIR_APLICACIONES="$HOME/.local/share/applications"
ARCHIVO_DESKTOP="$DIR_APLICACIONES/rma-maquetacion.desktop"

if [ ! -f "$RUTA_PYTHON" ]; then
    echo "[AVISO] No se encontró .venv en $DIR_PROYECTO."
    echo "Creando entorno virtual e instalando dependencias..."
    python3 -m venv "$DIR_PROYECTO/.venv"
    if [ -f "$DIR_PROYECTO/requirements.txt" ]; then
        "$DIR_PROYECTO/.venv/bin/pip" install --upgrade pip
        "$DIR_PROYECTO/.venv/bin/pip" install -r "$DIR_PROYECTO/requirements.txt"
    fi
fi

mkdir -p "$DIR_APLICACIONES"

cat << DESKTOP_EOF > "$ARCHIVO_DESKTOP"
[Desktop Entry]
Version=1.1.0
Type=Application
Name=Maquetador Editorial RMA
Comment=Sistema de Maquetación Editorial - IDACOR (CONICET - UNC)
Path=$DIR_PROYECTO
Exec=$RUTA_PYTHON $RUTA_APP
Icon=$RUTA_ICONO
Terminal=false
Categories=Office;Publishing;
StartupNotify=true
DESKTOP_EOF

chmod +x "$ARCHIVO_DESKTOP"
update-desktop-database "$DIR_APLICACIONES" 2>/dev/null || true

echo "✅ Lanzador instalado correctamente en: $ARCHIVO_DESKTOP"
echo "Ya podés buscar 'Maquetador Editorial RMA' en el menú de aplicaciones."
