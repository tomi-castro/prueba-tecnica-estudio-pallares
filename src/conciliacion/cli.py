"""Interfaz CLI para ejecutar el orquestador con un solo comando."""

from __future__ import annotations

import logging

from conciliacion.config import Settings
from conciliacion.orchestrator import OrquestadorCierre


def _configure_logging() -> None:
    try:
        from rich.logging import RichHandler  # type: ignore[import-not-found]

        logging.basicConfig(
            level=logging.INFO,
            format="%(message)s",
            handlers=[RichHandler(rich_tracebacks=True, show_path=False)],
        )
    except ImportError:
        logging.basicConfig(
            level=logging.INFO,
            format="%(asctime)s | %(levelname)-7s | %(message)s",
            datefmt="%H:%M:%S",
        )


def main() -> int:
    _configure_logging()
    settings = Settings.from_env()
    orquestador = OrquestadorCierre(settings=settings)
    state = orquestador.run()

    print("\n=== Resumen de ejecución ===")
    for ev in state.bitacora:
        print(f"  [{ev.fase:20s}] {ev.skill:22s} -> {ev.estado:8s} | {ev.detalle}")
    print(f"Hallazgos registrados: {len(state.hallazgos)}")
    return 0
