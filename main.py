"""Punto de entrada de un solo comando para ejecutar la conciliación."""

from __future__ import annotations

import sys
from pathlib import Path

# Permite ejecutar `python3 main.py` sin instalación editable previa
SRC_DIR = Path(__file__).resolve().parent / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from conciliacion.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
