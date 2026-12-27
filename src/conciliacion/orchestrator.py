"""Orquestador central del sistema de agentes y skills."""

from __future__ import annotations

import logging

from conciliacion.config import Settings
from conciliacion.llm import LLMClient
from conciliacion.models import (
    CierreMensualState,
    EventoOrquestador,
    Hallazgo,
    Severidad,
)
from conciliacion.skills import (
    BancoRetencionesSkill,
    BaseSkill,
    ConciliacionComprasSkill,
    ConciliacionPagosSkill,
    FacturasSkill,
    LibroComprasSkill,
    ReporteAuditorSkill,
    SkillResult,
)

logger = logging.getLogger(__name__)

ORDEN_FASES: tuple[str, ...] = (
    "ingesta",
    "conciliacion_compras",
    "conciliacion_pagos",
    "auditoria_reporte",
)


class OrquestadorCierre:
    """Coordina los skills del cierre mensual, maneja escalamientos y valida invariantes."""

    def __init__(self, settings: Settings, llm: LLMClient | None = None) -> None:
        self.settings = settings
        self.llm = llm or LLMClient(settings)
        self._skills: dict[str, BaseSkill] = {}
        self._registrar_skills_por_defecto()

    def _registrar_skills_por_defecto(self) -> None:
        for skill_cls in (
            FacturasSkill,
            LibroComprasSkill,
            BancoRetencionesSkill,
            ConciliacionComprasSkill,
            ConciliacionPagosSkill,
            ReporteAuditorSkill,
        ):
            self.register_skill(skill_cls(self.settings, self.llm))

    def register_skill(self, skill: BaseSkill) -> None:
        self._skills[skill.metadata.name] = skill

    def list_skills(self) -> list[BaseSkill]:
        return list(self._skills.values())

    def _resolver_orden_ejecucion(self) -> list[BaseSkill]:
        """Ordena los skills por fase y dependencias declaradas (orden topológico simple)."""
        plan: list[BaseSkill] = []
        ejecutados: set[str] = set()

        for fase in ORDEN_FASES:
            pendientes = [s for s in self._skills.values() if s.metadata.fase == fase]
            while pendientes:
                progreso = False
                for skill in list(pendientes):
                    if all(dep in ejecutados for dep in skill.metadata.depends_on):
                        plan.append(skill)
                        ejecutados.add(skill.metadata.name)
                        pendientes.remove(skill)
                        progreso = True
                if not progreso:
                    faltantes = [s.metadata.name for s in pendientes]
                    raise RuntimeError(f"Dependencia circular o faltante en fase '{fase}': {faltantes}")
        return plan

    def _registrar_evento(
        self,
        state: CierreMensualState,
        skill: BaseSkill,
        estado: str,
        result: SkillResult,
    ) -> None:
        state.bitacora.append(
            EventoOrquestador(
                fase=skill.metadata.fase,
                skill=skill.metadata.name,
                estado=estado,
                detalle=result.resumen,
                metricas=result.metricas,
            )
        )

    def _verificar_invariantes(self, state: CierreMensualState) -> None:
        """Controla consistencia contable global antes de emitir el Excel final."""
        # Ejemplo de invariante: un mismo Nro. de operación bancaria no debería
        # aplicarse con monto mayor al débito real (se completará al implementar pagos).
        vistos: dict[str, int] = {}
        for item in state.conciliacion_pagos:
            for imp in item.imputaciones:
                if imp.nro_operacion_banco:
                    vistos[imp.nro_operacion_banco] = vistos.get(imp.nro_operacion_banco, 0) + 1

        # Nota: un pago agrupado puede cancelar varias facturas, por eso acá solo dejamos
        # el gancho para validar que la suma aplicada por operación <= importe del débito.
        if state.hallazgos:
            logger.info("Invariantes revisadas. Hallazgos acumulados: %d", len(state.hallazgos))

    def run(self) -> CierreMensualState:
        """Ejecuta el pipeline agéntico completo con escalamiento de casos ambiguos."""
        state = CierreMensualState(periodo=self.settings.periodo_cierre)
        plan = self._resolver_orden_ejecucion()

        logger.info(
            "Iniciando cierre %s (%s) | LLM activo=%s | Skills=%d",
            self.settings.periodo_cierre,
            self.settings.razon_social_empresa,
            self.llm.enabled,
            len(plan),
        )

        for skill in plan:
            if skill.metadata.fase == "auditoria_reporte":
                self._verificar_invariantes(state)

            logger.info("-> Ejecutando skill '%s' (fase: %s)", skill.metadata.name, skill.metadata.fase)
            result = skill.run(state)

            if not result.ok:
                self._registrar_evento(state, skill, "ERROR", result)
                for err in result.errores:
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=skill.metadata.name,
                            severidad=Severidad.CRITICA,
                            categoria="ERROR_EJECUCION",
                            descripcion=err,
                        )
                    )
                logger.error("Skill '%s' reportó errores: %s", skill.metadata.name, result.errores)
                continue

            self._registrar_evento(state, skill, "OK", result)
            logger.info("   OK: %s", result.resumen)

            # Bucle de escalamiento: si el skill detectó casos ambiguos, el Orquestador
            # solicita una segunda pasada (típicamente asistida por LLM).
            if result.requiere_escalamiento and result.casos_ambiguos:
                logger.info(
                    "   Escalamiento activado en '%s' (%d casos ambiguos)",
                    skill.metadata.name,
                    len(result.casos_ambiguos),
                )
                esc_result = skill.resolve_escalated(state, result.casos_ambiguos)
                self._registrar_evento(state, skill, "ESCALADO", esc_result)
                logger.info("   Escalamiento finalizado: %s", esc_result.resumen)

        return state
