"""Skill 5: Conciliación de pagos a proveedores (Deuda vs Extracto ARS/USD y Retenciones)."""

from __future__ import annotations

from typing import Any

from conciliacion.models import CierreMensualState
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult


class ConciliacionPagosSkill(BaseSkill):
    metadata = SkillMetadata(
        name="conciliacion_pagos",
        description=(
            "Cruza facturas exigibles (noviembre + pendientes octubre ± NC/ND - retenciones) "
            "contra egresos bancarios ARS/USD en 2 pasadas: reglas deterministas + agente LLM."
        ),
        fase="conciliacion_pagos",
        uses_llm=True,
        depends_on=["conciliacion_compras", "banco_retenciones"],
    )

    def run(self, state: CierreMensualState) -> SkillResult:
        # TODO (Pasada 1 - Determinista / alta confianza):
        # 1. Consolidar universo exigible: comprobantes válidos de noviembre + Pendientes Octubre.
        # 2. Asociar Notas de Crédito / Débito y Retenciones con comprobante explícito.
        # 3. Filtrar egresos bancarios categoría PAGO_PROVEEDOR excluyendo los anulados por rechazo.
        # 4. Matchear por:
        #    a) Referencia explícita (ej. 'FC 0001-00004500').
        #    b) Proveedor identificado (CUIT / Alias CBU / nombre) + monto exacto (o neto de retenciones).
        #    c) Pagos en USD (Caja de Ahorro USD) contra facturas en USD, calculando diferencia de cambio.
        # 5. Enviar a casos_ambiguos los cheques sin beneficiario, pagos agrupados/parciales,
        #    retenciones sin factura y posibles pagos duplicados.

        casos_ambiguos: list[dict[str, Any]] = []
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen="[ESQUELETO] Pasada 1 determinista de conciliación de pagos ejecutada.",
            metricas={
                "facturas_evaluadas": len(state.conciliacion_pagos),
                "pagos_sin_asignar": len(state.pagos_no_identificados),
                "casos_para_llm": len(casos_ambiguos),
            },
            requiere_escalamiento=bool(casos_ambiguos),
            casos_ambiguos=casos_ambiguos,
        )

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        # TODO (Pasada 2 - Agente LLM resolutor):
        # Presentar al LLM únicamente el subconjunto reducido de pagos no asignados y facturas
        # pendientes del mismo período/rango, exigiendo salida estructurada (ImputacionPago)
        # con verificación aritmética posterior en Python antes de aceptar la propuesta.
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"[ESQUELETO] Pasada 2 LLM ejecutada sobre {len(casos)} caso(s) ambiguo(s).",
            metricas={"resueltos_por_llm": 0},
        )
