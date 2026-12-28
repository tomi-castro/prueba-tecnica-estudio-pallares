"""Contrato base para todos los skills coordinados por el Orquestador."""

from __future__ import annotations

from abc import ABC, abstractmethod
import hashlib
import json
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field

from conciliacion.config import Settings
from conciliacion.llm import LLMClient
from conciliacion.models import CierreMensualState


class SkillMetadata(BaseModel):
    """Descripción declarativa de un skill para planificación y trazabilidad."""

    name: str
    description: str
    fase: str  # "ingesta" | "conciliacion_compras" | "conciliacion_pagos" | "auditoria_reporte"
    uses_llm: bool = False
    depends_on: list[str] = Field(default_factory=list)


class SkillResult(BaseModel):
    """Resultado estandarizado que cada skill devuelve al Orquestador."""

    skill_name: str
    ok: bool = True
    resumen: str = ""
    metricas: dict[str, Any] = Field(default_factory=dict)
    requiere_escalamiento: bool = False
    casos_ambiguos: list[dict[str, Any]] = Field(default_factory=list)
    errores: list[str] = Field(default_factory=list)


class BaseSkill(ABC):
    """Interfaz común de los agentes/skills del sistema."""

    metadata: SkillMetadata
    _cache_filename: str | None = None

    def __init__(self, settings: Settings, llm: LLMClient) -> None:
        self.settings = settings
        self.llm = llm

    @property
    def _cache_path(self) -> Path:
        if not self._cache_filename:
            raise NotImplementedError(f"{self.__class__.__name__} no definió _cache_filename.")
        return self.settings.base_dir / ".cache" / self._cache_filename

    @staticmethod
    def _hash_payload(payload: Any) -> str:
        raw = json.dumps(payload, ensure_ascii=False, sort_keys=True)
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16]

    def _cargar_cache(self) -> dict[str, Any]:
        if not self._cache_path.exists():
            return {}
        try:
            data = json.loads(self._cache_path.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _guardar_cache(self, data: dict[str, Any]) -> None:
        self._cache_path.parent.mkdir(parents=True, exist_ok=True)
        self._cache_path.write_text(
            json.dumps(data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    @abstractmethod
    def run(self, state: CierreMensualState) -> SkillResult:
        """Ejecuta la responsabilidad principal del skill mutando el estado compartido."""

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        """Segunda pasada opcional invocada por el Orquestador para casos ambiguos."""
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"Sin rutina de escalamiento para {len(casos)} caso(s).",
            metricas={"casos_recibidos": len(casos)},
        )
