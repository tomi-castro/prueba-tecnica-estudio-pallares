"""Skill 6: Auditoría contable, resumen ejecutivo y generación del Excel en salida/."""

from __future__ import annotations

from conciliacion.models import CierreMensualState
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult


class ReporteAuditorSkill(BaseSkill):
    metadata = SkillMetadata(
        name="reporte_auditor",
        description=(
            "Genera el resumen ejecutivo para el contador y construye el Excel final "
            "de conciliación en salida/."
        ),
        fase="auditoria_reporte",
        uses_llm=True,
        depends_on=["conciliacion_compras", "conciliacion_pagos"],
    )

    def run(self, state: CierreMensualState) -> SkillResult:
        # TODO:
        # 1. Redactar resumen ejecutivo con LLM (o plantilla determinista si no hay API key)
        #    priorizando hallazgos críticos para el cierre contable de noviembre 2026.
        # 2. Construir el Excel en self.settings.output_excel_path con openpyxl:
        #    - Hoja 1: Resumen Ejecutivo (KPIs, totales con fórmulas =SUM/=SUMIF, alertas críticas)
        #    - Hoja 2: Conciliación Compras vs. Comprobantes
        #    - Hoja 3: Conciliación Pagos y Pendientes (Noviembre + Octubre)
        #    - Hoja 4: Cuenta Corriente por Proveedor
        #    - Hoja 5: Retenciones, Diferencias de Cambio y Movimientos Especiales (rechazos/duplicados)
        #    - Hoja 6: Bitácora del Orquestador / Trazabilidad

        state.resumen_ejecutivo = (
            "[ESQUELETO] Resumen ejecutivo pendiente de implementación de los skills."
        )
        state.ruta_excel_salida = str(self.settings.output_excel_path)

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"[ESQUELETO] Reporte configurado para generarse en {self.settings.output_excel_path.name}.",
            metricas={
                "hallazgos_totales": len(state.hallazgos),
                "ruta_salida": state.ruta_excel_salida,
            },
        )
