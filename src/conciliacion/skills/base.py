"""Contrato base para todos los skills coordinados por el Orquestador."""

from __future__ import annotations

from abc import ABC, abstractmethod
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

    def __init__(self, settings: Settings, llm: LLMClient) -> None:
        self.settings = settings
        self.llm = llm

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
