#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ ! -x ".venv/bin/conciliar" ]; then
    echo "Creando entorno virtual e instalando dependencias..."
    python3 -m venv .venv
    .venv/bin/pip install --upgrade pip --quiet
    .venv/bin/pip install -e . --quiet
fi

exec .venv/bin/conciliar "$@"
