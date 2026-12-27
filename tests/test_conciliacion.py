"""Tests de integración para los skills de conciliación de compras y pagos."""

from decimal import Decimal

from conciliacion.config import Settings
from conciliacion.models import EstadoConciliacionCompra, EstadoPago
from conciliacion.orchestrator import OrquestadorCierre


def test_conciliacion_completa_compras_y_pagos() -> None:
    # Corre usando caché local de visión/agentes o fallback determinista si no hay API key
    settings = Settings.from_env()
    settings_det = Settings(base_dir=settings.base_dir, gemini_api_key=None)
    state = OrquestadorCierre(settings=settings_det).run()

    # 1. Conciliación de compras: 66 ítems evaluados (con la caché de visión) o 60 (sin caché)
    assert len(state.conciliacion_compras) >= 60

    estados_compra = {it.clave: it.estado for it in state.conciliacion_compras}
    # Duplicado en Libro (Alquileres Ind. Oeste fila 44)
    assert estados_compra["30-54727428-9|FA|0003-00021242#fila44"] == EstadoConciliacionCompra.DUPLICADO_EN_LIBRO
    # Factura omitida del Libro (Limpieza Total)
    assert estados_compra["30-68381502-7|FA|0001-00015880"] == EstadoConciliacionCompra.SOLO_EN_FACTURAS
    # Emitida a otro receptor
    assert estados_compra["30-59650319-7|FA|0002-00002674"] == EstadoConciliacionCompra.OTRO_RECEPTOR
    # Fuera de período (diciembre)
    assert estados_compra["30-74263611-5|FA|0003-00001597"] == EstadoConciliacionCompra.FUERA_DE_PERIODO

    # Diferencias específicas en comprobantes matcheados
    por_clave_c = {it.clave: it for it in state.conciliacion_compras}
    # Seguridad Integral: -360.000
    assert por_clave_c["30-75200249-9|FA|0005-00023516"].diferencia_total == Decimal("-360000.00")
    # Química del Plata FB: -165.095,23 de IVA indebido
    assert por_clave_c["30-59638182-1|FB|0004-00007535"].ajuste_iva == Decimal("-165095.23")
    # Envases Litoral: +21.762,40 de percepción omitida
    assert por_clave_c["30-65087912-0|FA|0003-00012605"].ajuste_percepciones == Decimal("21762.40")
    # Match aproximado de typos (Transportes del Litoral PV 0003 vs 0002 y Lab Calidad Austral CUIT)
    assert por_clave_c["30-64800692-3|FA|0002-00019672"].estado == EstadoConciliacionCompra.CON_DIFERENCIAS
    assert por_clave_c["30-60368276-0|FA|0004-00002744"].estado == EstadoConciliacionCompra.CON_DIFERENCIAS

    # 2. Conciliación de pagos
    por_clave_p = {it.clave_comprobante: it for it in state.conciliacion_pagos}

    # Pago con retenciones explícitas (Ferretería Ind. Rosario)
    fir = por_clave_p["30-68675021-6|FA|0001-00013556"]
    assert fir.estado == EstadoPago.PAGADA
    assert fir.retenciones_aplicadas == Decimal("40842.53")

    # Pago con retenciones SIN nro. de comprobante (Climatización Integral)
    clim = por_clave_p["30-58439379-5|FA|0002-00020644"]
    assert clim.estado == EstadoPago.PAGADA
    assert clim.retenciones_aplicadas == Decimal("35070.66")

    # Compensada 100% por NC (Gráfica Moderna)
    assert por_clave_p["30-61966720-6|FA|0004-00012335"].estado == EstadoPago.COMPENSADA_NC

    # Saldo a favor por NC emitida tras el pago (Envases Litoral)
    env = por_clave_p["30-65087912-0|FA|0004-00022557"]
    assert env.estado == EstadoPago.SALDO_A_FAVOR
    assert env.saldo_pendiente == Decimal("-537611.37")

    # Pago duplicado (Mant. Edilicio Sur)
    mant = por_clave_p["30-71398247-1|FA|0003-00009693"]
    assert mant.estado == EstadoPago.PAGO_DUPLICADO
    assert len(mant.imputaciones) == 2

    # Pago parcial 50% (Distribuidora Eléctrica Norte oct)
    elec_oct = por_clave_p["30-53008657-8|FA|0001-00010555"]
    assert elec_oct.estado == EstadoPago.PAGADA_PARCIAL
    assert elec_oct.saldo_pendiente == Decimal("1358762.00")

    # Diferencia de cambio USD (Nubesoft)
    nub1 = por_clave_p["30-79666137-3|FA|0005-00009799"]
    nub2 = por_clave_p["30-79666137-3|FA|0005-00018283"]
    assert nub1.estado == EstadoPago.PAGADA and nub1.diferencia_cambio == Decimal("41219.96")
    assert nub2.estado == EstadoPago.PAGADA and nub2.diferencia_cambio == Decimal("-28795.10")

    # Factura de diciembre tiene saldo_al_cierre_nov == 0
    dic_fact = por_clave_p["30-74263611-5|FA|0003-00001597"]
    assert dic_fact.saldo_al_cierre_nov == Decimal("0.00")
    assert dic_fact.estado == EstadoPago.PAGADA

    # Exactamente 2 pagos genuinamente no identificados (CUIT desconocido + cheque sin factura)
    assert len(state.pagos_no_identificados) == 2
    assert {m.nro_operacion for m in state.pagos_no_identificados} == {"256632161", "203008876"}

    # Sin violaciones de invariantes del orquestador
    invariantes_rotas = [h for h in state.hallazgos if h.origen_skill == "orquestador"]
    assert not invariantes_rotas
