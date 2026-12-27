"""Skill 4: Conciliación entre Comprobantes recibidos y Libro IVA Compras."""

from __future__ import annotations

from typing import Any

from conciliacion.models import CierreMensualState
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult


class ConciliacionComprasSkill(BaseSkill):
    metadata = SkillMetadata(
        name="conciliacion_compras",
        description=(
            "Cruza comprobantes extraídos contra el Libro de Compras de noviembre "
            "para detectar omisiones, duplicados y diferencias de importes/datos fiscales."
        ),
        fase="conciliacion_compras",
        uses_llm=True,
        depends_on=["facturas", "libro_compras"],
    )

    def run(self, state: CierreMensualState) -> SkillResult:
        # TODO:
        # 1. Detectar filas duplicadas dentro del propio Libro de Compras.
        # 2. Matchear Comprobante <-> RegistroLibro por clave normalizada (CUIT + tipo + pto_vta-nro).
        # 3. Buscar matches aproximados para detectar typos en CUIT, punto de venta o tipo de comprobante.
        # 4. Comparar fecha, neto gravado, no gravado/exento, IVA, percepciones, total y tipo de cambio (USD/EUR).
        # 5. Clasificar faltantes: SOLO_EN_FACTURAS, SOLO_EN_LIBRO, FUERA_DE_PERIODO.
        # 6. Marcar discrepancias complejas para explicación/revisión por LLM.

        casos_ambiguos: list[dict[str, Any]] = []
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen="[ESQUELETO] Cruce Comprobantes vs. Libro de Compras ejecutado.",
            metricas={
                "items_conciliados": len(state.conciliacion_compras),
                "casos_ambiguos": len(casos_ambiguos),
            },
            requiere_escalamiento=bool(casos_ambiguos),
            casos_ambiguos=casos_ambiguos,
        )

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        # TODO: Usar LLM para diagnosticar desvíos complejos y redactar observaciones contables.
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"[ESQUELETO] Revisión LLM de {len(casos)} discrepancia(s) de compras.",
            metricas={"discrepancias_analizadas": len(casos)},
        )
