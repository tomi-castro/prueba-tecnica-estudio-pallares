"""Tests para ReporteAuditorSkill y el Excel generado en salida/."""

from pathlib import Path

import openpyxl

from conciliacion.config import Settings
from conciliacion.orchestrator import OrquestadorCierre


def test_generacion_excel_salida_y_formulas(tmp_path: Path) -> None:
    settings_base = Settings.from_env()
    # Ejecutamos en modo offline/caché escribiendo sobre salida/ real o temporal verificada
    settings = Settings(base_dir=settings_base.base_dir, gemini_api_key=None)
    state = OrquestadorCierre(settings=settings).run()

    excel_path = Path(state.ruta_excel_salida)
    assert excel_path.exists()
    assert excel_path.stat().st_size > 10_000
    assert "**" not in state.resumen_ejecutivo

    wb = openpyxl.load_workbook(excel_path, data_only=False)
    try:
        assert wb.sheetnames == [
            "Resumen Ejecutivo",
            "Compras vs Comprobantes",
            "Pagos y Pendientes",
            "Cta Cte por Proveedor",
            "Hallazgos y Banco",
            "Retenciones y Bitácora",
        ]

        # Verificar que Resumen Ejecutivo usa fórmulas vivas
        ws_res = wb["Resumen Ejecutivo"]
        assert str(ws_res["F6"].value).startswith("=SUM(")
        assert str(ws_res["F8"].value) == "=F6+F7"
        assert str(ws_res["B12"].value).startswith("=COUNTIF(")
        assert str(ws_res["B22"].value).startswith("=SUMIF(")

        # Verificar totales por moneda en Pagos y Pendientes
        ws_pag = wb["Pagos y Pendientes"]
        assert str(ws_pag["M4"].value).startswith("=I4-J4-K4-L4")
        etiquetas_tot = [ws_pag.cell(r, 1).value for r in range(ws_pag.max_row - 2, ws_pag.max_row + 1)]
        assert etiquetas_tot == ["TOTAL ARS", "TOTAL USD", "TOTAL EUR"]

        # Verificar SUMIFS en Cta Cte por Proveedor
        ws_cta = wb["Cta Cte por Proveedor"]
        assert str(ws_cta["J4"].value).startswith("=SUMIFS(")
    finally:
        wb.close()

    # Verificar que los valores cacheados (<v>) quedaron inyectados para visores sin motor de cálculo
    wb_val = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        ws_res_val = wb_val["Resumen Ejecutivo"]
        assert ws_res_val["F6"].value is not None and ws_res_val["F6"].value > 140_000_000
        assert ws_res_val["F8"].value is not None and ws_res_val["F8"].value > 140_000_000
        assert ws_res_val["B12"].value is not None and ws_res_val["B12"].value > 0
        assert ws_res_val["D22"].value is not None and ws_res_val["D22"].value > 60_000_000
        assert ws_res_val["F22"].value is not None and ws_res_val["F22"].value > 7_000_000
        assert wb_val["Pagos y Pendientes"]["M4"].value is not None
        assert wb_val["Cta Cte por Proveedor"]["J4"].value is not None
    finally:
        wb_val.close()
