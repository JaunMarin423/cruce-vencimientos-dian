#!/bin/bash
DIR="$(cd "$(dirname "$0")" && pwd)"
EXEC="$DIR/dist/ProcesadorDIAN"

echo "=========================================="
echo "  Procesador de Vencimientos DIAN"
echo "=========================================="
echo ""

if [ -f "$EXEC" ]; then
    echo "Modo: ejecutable portátil"
    echo ""
    echo "=========================================="
    echo "  Abre tu navegador en:"
    echo "  →  http://localhost:5000"
    echo "=========================================="
    echo ""
    "$EXEC"
else
    echo "Modo: Python (requiere dependencias)"
    echo ""
    pip3 install -q -r "$DIR/requirements.txt" 2>/dev/null
    echo "=========================================="
    echo "  Abre tu navegador en:"
    echo "  →  http://localhost:5000"
    echo "=========================================="
    echo ""
    python3 "$DIR/app.py"
fi