"""Tests básicos de humo para verificar configuración y orquestador."""

from conciliacion.config import Settings
from conciliacion.orchestrator import OrquestadorCierre


def test_orquestador_resuelve_orden_y_ejecuta_en_modo_determinista() -> None:
    settings = Settings.from_env()
    orq = OrquestadorCierre(settings=settings)
    plan = [s.metadata.name for s in orq._resolver_orden_ejecucion()]

    assert plan.index("libro_compras") < plan.index("banco_retenciones")
    assert plan.index("facturas") < plan.index("conciliacion_compras")
    assert plan.index("conciliacion_compras") < plan.index("conciliacion_pagos")
    assert plan.index("conciliacion_pagos") < plan.index("reporte_auditor")

    state = orq.run()
    assert len(state.bitacora) >= 6
    assert all(ev.estado != "ERROR" for ev in state.bitacora)
