#!/usr/bin/env bash
PROYECTO="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$PROYECTO" || exit 1

if [ -x "$PROYECTO/.venv/bin/python" ]; then
    PY="$PROYECTO/.venv/bin/python"
elif [ -x "$PROYECTO/venv/bin/python" ]; then
    PY="$PROYECTO/venv/bin/python"
elif [ -x "$HOME/venv/bin/python" ]; then
    PY="$HOME/venv/bin/python"
else
    PY="$(command -v python3)"
fi

export PATH="$(dirname "$PY"):$PATH"

# Si ya está corriendo en 8080, abrir pestaña y salir
if ss -tln 2>/dev/null | grep -q ':8080 '; then
    xdg-open "http://127.0.0.1:8080" >/dev/null 2>&1 &
    exit 0
fi

# Esperar hasta 30s a que levante el puerto 8080 y abrir navegador
(
    for i in {1..60}; do
        if ss -tln 2>/dev/null | grep -q ':8080 '; then
            xdg-open "http://127.0.0.1:8080" >/dev/null 2>&1 &
            exit 0
        fi
        sleep 0.5
    done
    command -v notify-send >/dev/null && notify-send "Colchiqui" "No pudo iniciar. Revisá colchiqui.log"
) &

# Arrancar NiceGUI
exec "$PY" app_gui.py > "$PROYECTO/colchiqui.log" 2>&1
