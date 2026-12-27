"""Tests unitarios y de integración para la fase de ingesta y normalización."""

from datetime import date
from decimal import Decimal

from conciliacion.config import Settings
from conciliacion.llm import LLMClient
from conciliacion.models import CategoriaMovimientoBanco, CierreMensualState, Moneda, TipoComprobante
from conciliacion.parsing import (
    normalizar_cuit,
    normalizar_pv_numero,
    normalizar_tipo_comprobante,
    parsear_decimal,
    parsear_fecha,
)
from conciliacion.skills import BancoRetencionesSkill, FacturasSkill, LibroComprasSkill


def test_utilidades_parsing() -> None:
    assert normalizar_cuit("30762856489") == "30-76285648-9"
    assert normalizar_pv_numero("5-16795") == ("0005", "00016795")
    assert normalizar_pv_numero("00004", "00016291") == ("0004", "00016291")
    assert normalizar_tipo_comprobante("Factura A") == TipoComprobante.FA
    assert normalizar_tipo_comprobante(None, codigo_afip="03") == TipoComprobante.NC_A

    assert parsear_decimal("$ 1.917.992,75") == Decimal("1917992.75")
    assert parsear_decimal("(537.611,37)") == Decimal("-537611.37")
    assert parsear_decimal("ARS 8,204,783.04", formato_anglosajon=True) == Decimal("8204783.04")

    f1, avisos1 = parsear_fecha("17-Nov-2026")
    assert f1 == date(2026, 11, 17) and not avisos1

    f2, avisos2 = parsear_fecha("11/05/2026", mes_esperado=11, anio_esperado=2026)
    assert f2 == date(2026, 11, 5) and len(avisos2) == 1


def test_ingesta_libro_compras() -> None:
    settings = Settings.from_env()
    state = CierreMensualState()
    res = LibroComprasSkill(settings, LLMClient(settings)).run(state)

    assert res.ok
    assert len(state.proveedores) == 30
    assert len(state.cotizaciones) == 46
    assert len(state.pendientes_octubre) == 32
    assert len(state.libro_compras) == 63

    # Verifica que el CUIT faltante en fila 35 (Telecomunicaciones Pampa) se completó desde Proveedores
    fila_35 = next(r for r in state.libro_compras if r.fila_excel == 35)
    assert fila_35.cuit == "30-74263611-5"

    # Verifica detección del error de suma en fila 37 (Seguridad Integral) y CUIT typo en fila 62
    categorias = {h.categoria for h in state.hallazgos}
    assert "ERROR_SUMA_LIBRO" in categorias
    assert "CUIT_NO_EN_PADRON" in categorias
    assert "FECHA_FORMATO_AMBIGUO" in categorias


def test_ingesta_banco_y_retenciones() -> None:
    settings = Settings.from_env()
    llm = LLMClient(settings)
    state = CierreMensualState()
    LibroComprasSkill(settings, llm).run(state)
    res = BancoRetencionesSkill(settings, llm).run(state)

    assert res.ok
    ars = [m for m in state.movimientos_banco if m.cuenta == "CC_ARS"]
    usd = [m for m in state.movimientos_banco if m.cuenta == "CA_USD"]
    assert len(ars) == 2890
    assert len(usd) == 12
    assert res.metricas["continuaciones_unidas"] == 63
    assert res.metricas["rechazos_anulados"] == 1
    assert len(state.retenciones) == 8

    # Los únicos pagos a proveedores sin CUIT detectado deben ser los 3 CHEQUE CLEARING
    sin_cuit = [
        m
        for m in state.movimientos_banco
        if m.categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR and not m.cuit_detectado
    ]
    assert len(sin_cuit) == 3
    assert all("CHEQUE CLEARING" in m.concepto for m in sin_cuit)

    # Verifica que los 2 pagos en USD a Nubesoft identificaron el proveedor
    pagos_usd = [
        m
        for m in usd
        if m.categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR and m.moneda == Moneda.USD
    ]
    assert len(pagos_usd) == 2
    assert all(m.cuit_detectado == "30-79666137-3" for m in pagos_usd)


def test_ingesta_facturas_digitales(monkeypatch) -> None:
    settings = Settings.from_env()
    # Forzamos modo determinista (sin API key ni caché previa) para test unitario offline reproducible
    settings_offline = Settings(base_dir=settings.base_dir, gemini_api_key=None)
    skill = FacturasSkill(settings_offline, LLMClient(settings_offline))
    monkeypatch.setattr(skill, "_cargar_cache", lambda: {})
    state = CierreMensualState()
    res = skill.run(state)

    assert res.ok
    assert res.metricas["corruptos"] == 1
    assert res.metricas["remitos_descartados"] == 1
    assert res.metricas["pendientes_vision"] == 7
    # 58 PDFs digitales: 1 remito descartado, 1 duplicado físico descartado, +1 por PDF con 2 facturas = 57 únicos
    assert len(state.comprobantes) == 57
    assert all(c.confianza == 1.0 for c in state.comprobantes)

    # Verifica que transportes_andinos_nov.pdf separó ambos comprobantes
    claves = {f"{c.punto_venta}-{c.numero}" for c in state.comprobantes}
    assert "0005-00011285" in claves
    assert "0002-00020220" in claves

    # Verifica detección de anomalías reales
    categorias = {h.categoria for h in state.hallazgos}
    assert "ARCHIVO_CORRUPTO" in categorias
    assert "DOCUMENTO_NO_FISCAL_REMITO" in categorias
    assert "COMPROBANTE_OTRO_RECEPTOR" in categorias
    assert "ARCHIVO_FACTURA_DUPLICADO" in categorias
    assert "ERROR_ARITMETICO_FACTURA" in categorias
    assert "PDF_MULTICOMPROBANTE" in categorias
