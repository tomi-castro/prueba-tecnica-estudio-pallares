"""Configuración del sistema de conciliación (rutas, parámetros contables y LLM)."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path


def _load_dotenv_file(env_path: Path) -> None:
    """Carga variables de .env usando python-dotenv si está disponible, o parser básico."""
    if not env_path.exists():
        return
    try:
        from dotenv import load_dotenv  # type: ignore[import-not-found]

        load_dotenv(env_path)
        return
    except ImportError:
        pass

    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def _detectar_base_dir() -> Path:
    """Resuelve la raíz del proyecto tanto en instalación editable como en site-packages (Docker)."""
    env_dir = os.getenv("CONCILIACION_BASE_DIR")
    if env_dir:
        return Path(env_dir).resolve()

    candidato_pkg = Path(__file__).resolve().parents[2]
    if (candidato_pkg / "data").is_dir():
        return candidato_pkg

    cwd = Path.cwd().resolve()
    if (cwd / "data").is_dir():
        return cwd

    return candidato_pkg


@dataclass(frozen=True)
class Settings:
    """Configuración centralizada de rutas y parámetros de ejecución."""

    base_dir: Path = field(default_factory=_detectar_base_dir)
    periodo_cierre: str = "2026-11"
    cuit_empresa: str = "30-63380612-9"
    razon_social_empresa: str = "DISTRIBUIDORA ANDINA S.A."
    llm_provider: str = "gemini"
    llm_model: str = "gemini-3.5-flash-lite"
    gemini_api_key: str | None = None

    @property
    def data_dir(self) -> Path:
        return self.base_dir / "data"

    @property
    def facturas_dir(self) -> Path:
        return self.data_dir / "facturas"

    @property
    def libro_compras_path(self) -> Path:
        return self.data_dir / "libro_compras.xlsx"

    @property
    def extracto_bancario_path(self) -> Path:
        return self.data_dir / "banco" / "extracto_bancario.xlsx"

    @property
    def retenciones_path(self) -> Path:
        return self.data_dir / "retenciones_practicadas.csv"

    @property
    def salida_dir(self) -> Path:
        return self.base_dir / "salida"

    @property
    def output_excel_path(self) -> Path:
        return self.salida_dir / "conciliacion_noviembre_2026.xlsx"

    @classmethod
    def from_env(cls, base_dir: Path | None = None) -> Settings:
        root = base_dir or _detectar_base_dir()
        _load_dotenv_file(root / ".env")
        return cls(
            base_dir=root,
            llm_provider=os.getenv("LLM_PROVIDER", "gemini").strip().lower(),
            llm_model=os.getenv("LLM_MODEL", "gemini-3.5-flash-lite").strip(),
            gemini_api_key=os.getenv("GEMINI_API_KEY") or None,
        )
