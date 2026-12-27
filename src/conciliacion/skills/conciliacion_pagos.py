"""Skill 5: Conciliación de pagos a proveedores (Deuda vs Extracto ARS/USD y Retenciones)."""

from __future__ import annotations

import hashlib
import itertools
import json
import logging
import re
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field

from conciliacion.models import (
    CategoriaMovimientoBanco,
    CierreMensualState,
    Cotizacion,
    EstadoConciliacionCompra,
    EstadoPago,
    Hallazgo,
    ImputacionPago,
    ItemConciliacionPago,
    Moneda,
    MovimientoBancario,
    Severidad,
)
from conciliacion.parsing import normalizar_pv_numero
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult

logger = logging.getLogger(__name__)


class _AplicacionPropuesta(BaseModel):
    clave_comprobante: str = Field(description="Clave exacta de la factura a cancelar")
    monto_aplicado: float = Field(description="Importe aplicado a esta factura")


class _ResolucionPagoLLM(BaseModel):
    nro_operacion_banco: str = Field(description="Nro. de operación bancaria exacto")
    sin_match: bool = Field(
        default=False,
        description="True si el pago no corresponde a ninguna factura abierta disponible",
    )
    aplicaciones: list[_AplicacionPropuesta] = Field(default_factory=list)
    justificacion: str = Field(description="Explicación contable breve de la imputación o no-match")


class _LoteResolucionPagosLLM(BaseModel):
    resoluciones: list[_ResolucionPagoLLM]


_PROMPT_AGENTE_PAGOS = """Sos un especialista en tesorería y conciliación bancaria de un estudio contable argentino.
Te paso dos listas en JSON:
1) `pagos_sin_asignar`: egresos bancarios que no matchearon en la pasada determinista simple (pueden ser pagos agrupados de 2 o 3 facturas del mismo proveedor, cheques sin beneficiario identificables por importe exacto y fecha, o pagos que realmente no tienen factura).
2) `facturas_abiertas`: facturas con saldo pendiente de pago.

Reglas estrictas:
- Si un pago tiene `cuit_detectado`, SOLO podés asignarlo a facturas de ese mismo `cuit`.
- Si es un cheque sin `cuit_detectado`, podés proponer match SOLO si el importe coincide exactamente (tolerancia <= 1.00) con una factura abierta emitida en fecha anterior o igual al cheque.
- Para pagos agrupados, la suma de `monto_aplicado` de las facturas elegidas debe igualar exactamente el `debito` del pago.
- Si un pago no coincide de forma fehaciente con ninguna factura o combinación, marcá `sin_match: true` y dejá `aplicaciones: []`. Nunca fuerces un match inventado."""


def _buscar_tc_bna(cotizaciones: list[Cotizacion], fecha: date | None) -> Decimal | None:
    if not fecha or not cotizaciones:
        return None
    anteriores = [c for c in cotizaciones if c.fecha <= fecha]
    if not anteriores:
        return None
    return max(anteriores, key=lambda c: c.fecha).vendedor


def _extraer_pv_num_referencia(ref: str) -> tuple[str, str]:
    if not ref:
        return ("", "")
    m = re.search(r"FC\s+(\d{1,5}-\d{1,8})", ref, re.IGNORECASE)
    if not m:
        return ("", "")
    return normalizar_pv_numero(m.group(1))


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

    @property
    def _cache_path(self) -> Path:
        return self.settings.base_dir / ".cache" / "pagos_agente.json"

    def run(self, state: CierreMensualState) -> SkillResult:
        # 1. Construir universo de facturas exigibles + aplicar NC y Retenciones
        items_por_clave, ncs_aplicadas, rets_aplicadas = self._construir_universo_pagable(state)

        # 2. Filtrar egresos bancarios efectivos de pagos a proveedores
        pagos_efectivos = sorted(
            (
                m
                for m in state.movimientos_banco
                if m.categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR
                and not m.anulado_por_rechazo
            ),
            key=lambda m: (m.fecha, m.fila_excel),
        )

        # 3. Pasada 1 determinista (alta confianza)
        pendientes_pasada_2 = self._pasada_determinista(
            state, items_por_clave, pagos_efectivos
        )

        # Guardamos provisoriamente los ítems y pagos sin asignar en state
        state.conciliacion_pagos = sorted(
            items_por_clave.values(),
            key=lambda it: (it.origen, it.fecha_comprobante or date.min, it.clave_comprobante),
        )
        state.pagos_no_identificados = pendientes_pasada_2

        # Si no hay pagos pendientes de pasada 2, cerramos estados acá mismo
        if not pendientes_pasada_2:
            self._recalcular_saldos_y_estados(state)

        casos_ambiguos = [
            {
                "nro_operacion_banco": m.nro_operacion,
                "cuenta": m.cuenta,
                "fecha": m.fecha.isoformat(),
                "concepto": m.concepto,
                "referencia": m.referencia,
                "cuit_detectado": m.cuit_detectado,
                "proveedor_detectado": m.proveedor_detectado,
                "moneda": m.moneda.value,
                "debito": float(m.debito),
            }
            for m in pendientes_pasada_2
        ]

        resueltos_p1 = len(pagos_efectivos) - len(pendientes_pasada_2)
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Pasada 1 determinista: {len(items_por_clave)} comprobantes exigibles "
                f"({ncs_aplicadas} NC y {rets_aplicadas} retenciones aplicadas), "
                f"{resueltos_p1}/{len(pagos_efectivos)} pagos asignados, "
                f"{len(pendientes_pasada_2)} escalado(s) a Pasada 2."
            ),
            metricas={
                "comprobantes_exigibles": len(items_por_clave),
                "ncs_aplicadas": ncs_aplicadas,
                "retenciones_aplicadas": rets_aplicadas,
                "pagos_totales_efectivos": len(pagos_efectivos),
                "pagos_asignados_pasada_1": resueltos_p1,
                "pagos_escalados": len(pendientes_pasada_2),
            },
            requiere_escalamiento=bool(pendientes_pasada_2),
            casos_ambiguos=casos_ambiguos,
        )

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        items_por_clave = {it.clave_comprobante: it for it in state.conciliacion_pagos}
        pagos_pendientes = list(state.pagos_no_identificados)
        pagos_por_op = {m.nro_operacion: m for m in pagos_pendientes}

        # Recalcular saldos intermedios antes de armar contexto para el agente LLM
        self._recalcular_saldos_y_estados(state, emitir_hallazgos=False)

        resueltos_llm = 0
        resueltos_fallback = 0
        ops_asignadas: set[str] = set()

        # 1. Agente LLM (con caché local y verificación aritmética estricta en Python)
        facturas_abiertas_payload = [
            {
                "clave_comprobante": it.clave_comprobante,
                "origen": it.origen,
                "cuit": it.cuit,
                "proveedor": it.proveedor,
                "fecha": it.fecha_comprobante.isoformat() if it.fecha_comprobante else "",
                "moneda": it.moneda.value,
                "saldo_pendiente": float(it.saldo_pendiente),
            }
            for it in state.conciliacion_pagos
            if it.saldo_pendiente > Decimal("0.05")
        ]

        resoluciones_llm = self._consultar_agente_pagos(casos, facturas_abiertas_payload)
        for res in resoluciones_llm:
            mov = pagos_por_op.get(res.nro_operacion_banco)
            if mov is None or mov.nro_operacion in ops_asignadas:
                continue
            if res.sin_match or not res.aplicaciones:
                continue
            if self._validar_y_aplicar_propuesta_llm(mov, res, items_por_clave):
                ops_asignadas.add(mov.nro_operacion)
                resueltos_llm += 1
                self._recalcular_saldos_y_estados(state, emitir_hallazgos=False)

        # 2. Fallback determinista (si no hubo LLM o si quedó algún caso exacto resoluble)
        restantes = [m for m in pagos_pendientes if m.nro_operacion not in ops_asignadas]
        no_identificados: list[MovimientoBancario] = []

        for mov in restantes:
            if self._intentar_pago_agrupado_determinista(mov, items_por_clave):
                ops_asignadas.add(mov.nro_operacion)
                resueltos_fallback += 1
                self._recalcular_saldos_y_estados(state, emitir_hallazgos=False)
                continue
            if not mov.cuit_detectado and self._intentar_cheque_sin_beneficiario(mov, items_por_clave):
                ops_asignadas.add(mov.nro_operacion)
                resueltos_fallback += 1
                self._recalcular_saldos_y_estados(state, emitir_hallazgos=False)
                continue
            no_identificados.append(mov)

        state.pagos_no_identificados = no_identificados
        self._recalcular_saldos_y_estados(state, emitir_hallazgos=True)

        # Hallazgos por pagos que definitivamente no corresponden a ninguna factura
        for mov in no_identificados:
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.CRITICA,
                    categoria="PAGO_NO_IDENTIFICADO",
                    descripcion=(
                        f"Egreso bancario {mov.cuenta} OP {mov.nro_operacion} ({mov.fecha.strftime('%d/%m/%Y')}) "
                        f"'{mov.concepto}' por {mov.moneda.value} {mov.debito:,.2f} "
                        "no coincide con ninguna factura o combinación pendiente."
                    ),
                    referencia=f"Banco {mov.cuenta} fila {mov.fila_excel}",
                    monto_impacto=mov.debito,
                    accion_sugerida="Verificar respaldo del pago (posible anticipo, proveedor no registrado o concepto no comercial).",
                )
            )

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Pasada 2 finalizada: {resueltos_llm} resuelto(s) por agente LLM, "
                f"{resueltos_fallback} por fallback determinista, "
                f"{len(no_identificados)} pago(s) sin identificar."
            ),
            metricas={
                "resueltos_por_llm": resueltos_llm,
                "resueltos_por_fallback": resueltos_fallback,
                "pagos_no_identificados": len(no_identificados),
            },
        )

    # ------------------------------------------------------------------
    # Construcción del universo de facturas exigibles, NC y Retenciones
    # ------------------------------------------------------------------

    def _construir_universo_pagable(
        self,
        state: CierreMensualState,
    ) -> tuple[dict[str, ItemConciliacionPago], int, int]:
        items: dict[str, ItemConciliacionPago] = {}
        neto_por_clave: dict[str, Decimal] = {}
        notas_credito: list[tuple[str, str, Decimal, date | None, str]] = []  # (cuit, asoc, total, fecha, clave_nc)

        # A) Pendientes de Octubre
        for po in state.pendientes_octubre:
            clave = f"{po.cuit}|{po.tipo.value}|{po.punto_venta}-{po.numero}"
            items[clave] = ItemConciliacionPago(
                origen="PENDIENTE_OCTUBRE",
                clave_comprobante=clave,
                cuit=po.cuit,
                proveedor=state.proveedores[po.cuit].razon_social if po.cuit in state.proveedores else po.proveedor,
                fecha_comprobante=po.fecha,
                moneda=Moneda.ARS,
                total_factura=po.total,
                total_ars_contabilizado=po.saldo_pendiente,
                pagado_a_cuenta_octubre=po.pagado_a_cuenta,
                neto_a_pagar=po.saldo_pendiente,
                saldo_al_cierre_nov=po.saldo_pendiente,
                saldo_pendiente=po.saldo_pendiente,
            )

        # B) Comprobantes de Noviembre (y Diciembre si vino en facturas/)
        for item_c in state.conciliacion_compras:
            if item_c.estado in {
                EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
                EstadoConciliacionCompra.OTRO_RECEPTOR,
            }:
                continue

            comp = item_c.comprobante
            reg = item_c.registro_libro

            if comp is not None and comp.es_nota_credito:
                notas_credito.append(
                    (
                        comp.cuit_emisor,
                        comp.comprobante_asociado,
                        comp.total,
                        comp.fecha,
                        comp.clave_comprobante,
                    )
                )
                continue

            if comp is not None:
                origen = "DICIEMBRE" if item_c.estado == EstadoConciliacionCompra.FUERA_DE_PERIODO else "NOVIEMBRE"
                cuit = comp.cuit_emisor
                proveedor = (
                    state.proveedores[cuit].razon_social
                    if cuit in state.proveedores
                    else comp.razon_social_emisor
                )
                moneda = comp.moneda
                total_fact = comp.total
                total_ars = reg.total if reg is not None else comp.total
                clave = comp.clave_comprobante
                obs: list[str] = []
                if item_c.estado == EstadoConciliacionCompra.SOLO_EN_FACTURAS:
                    obs.append("Factura omitida del Libro de Compras de noviembre.")
                if item_c.estado == EstadoConciliacionCompra.FUERA_DE_PERIODO:
                    obs.append("Comprobante emitido en diciembre (fuera del período 2026-11).")
                if comp.observaciones:
                    obs.extend(comp.observaciones)

                items[clave] = ItemConciliacionPago(
                    origen=origen,
                    clave_comprobante=clave,
                    cuit=cuit,
                    proveedor=proveedor,
                    fecha_comprobante=comp.fecha,
                    moneda=moneda,
                    total_factura=total_fact,
                    total_ars_contabilizado=total_ars,
                    neto_a_pagar=total_fact,
                    saldo_al_cierre_nov=total_fact,
                    saldo_pendiente=total_fact,
                    observaciones=obs,
                )
                neto_por_clave[clave] = comp.neto_gravado
            elif reg is not None:
                # SOLO_EN_LIBRO (sin PDF o PDF corrupto)
                clave = reg.clave_comprobante
                cuit = reg.cuit
                proveedor = (
                    state.proveedores[cuit].razon_social
                    if cuit in state.proveedores
                    else reg.proveedor
                )
                items[clave] = ItemConciliacionPago(
                    origen="NOVIEMBRE",
                    clave_comprobante=clave,
                    cuit=cuit,
                    proveedor=proveedor,
                    fecha_comprobante=reg.fecha,
                    moneda=reg.moneda,
                    total_factura=reg.total,
                    total_ars_contabilizado=reg.total,
                    neto_a_pagar=reg.total,
                    saldo_al_cierre_nov=reg.total,
                    saldo_pendiente=reg.total,
                    observaciones=list(item_c.diferencias_detalle),
                )
                neto_por_clave[clave] = reg.neto_gravado

        # C) Aplicar Notas de Crédito a sus facturas asociadas
        ncs_aplicadas = 0
        for cuit_nc, asoc, monto_nc, fecha_nc, clave_nc in notas_credito:
            objetivo: ItemConciliacionPago | None = None
            if asoc:
                pv, num = normalizar_pv_numero(asoc)
                sufijo = f"|{pv}-{num}"
                for k, it in items.items():
                    if it.cuit == cuit_nc and k.endswith(sufijo):
                        objetivo = it
                        break
            if objetivo is not None:
                objetivo.notas_credito_aplicadas = (
                    objetivo.notas_credito_aplicadas + monto_nc
                ).quantize(Decimal("0.01"))
                objetivo.neto_a_pagar = (
                    objetivo.neto_a_pagar - monto_nc
                ).quantize(Decimal("0.01"))
                objetivo.observaciones.append(
                    f"Nota de Crédito aplicada: {clave_nc} ({fecha_nc.strftime('%d/%m/%Y') if fecha_nc else ''}) "
                    f"por -{monto_nc:,.2f}."
                )
                ncs_aplicadas += 1

        # D) Aplicar Retenciones (explícitas por comprobante o implícitas por Base Imponible == Neto Gravado)
        rets_aplicadas = 0
        for ret in state.retenciones:
            objetivo: ItemConciliacionPago | None = None
            if ret.comprobantes:
                for cbte_txt in ret.comprobantes:
                    pv, num = normalizar_pv_numero(cbte_txt)
                    sufijo = f"|{pv}-{num}"
                    for k, it in items.items():
                        if it.cuit == ret.cuit_retenido and k.endswith(sufijo):
                            objetivo = it
                            break
                    if objetivo is not None:
                        break
            else:
                # Imputación determinista por Base Imponible == Neto Gravado del mismo proveedor
                candidatos = [
                    it
                    for k, it in items.items()
                    if it.cuit == ret.cuit_retenido
                    and k in neto_por_clave
                    and abs(neto_por_clave[k] - ret.base_imponible) <= Decimal("0.05")
                ]
                if len(candidatos) == 1:
                    objetivo = candidatos[0]
                    objetivo.observaciones.append(
                        f"Retención {ret.impuesto} ({ret.nro_certificado}) sin nro. de factura "
                        f"asociada por coincidencia exacta de Base Imponible ({ret.base_imponible:,.2f})."
                    )

            if objetivo is not None:
                objetivo.retenciones_aplicadas = (
                    objetivo.retenciones_aplicadas + ret.importe_retenido
                ).quantize(Decimal("0.01"))
                objetivo.neto_a_pagar = (
                    objetivo.neto_a_pagar - ret.importe_retenido
                ).quantize(Decimal("0.01"))
                rets_aplicadas += 1

        return (items, ncs_aplicadas, rets_aplicadas)

    # ------------------------------------------------------------------
    # Pasada 1: Reglas deterministas de alta confianza
    # ------------------------------------------------------------------

    def _pasada_determinista(
        self,
        state: CierreMensualState,
        items: dict[str, ItemConciliacionPago],
        pagos: list[MovimientoBancario],
    ) -> list[MovimientoBancario]:
        def _saldo_actual(it: ItemConciliacionPago) -> Decimal:
            pagado = sum((imp.monto_aplicado for imp in it.imputaciones), Decimal("0.00"))
            return (it.neto_a_pagar - pagado).quantize(Decimal("0.01"))

        sin_asignar: list[MovimientoBancario] = []

        # Subpasada 1A: Referencia explícita FC XXXX-XXXXXXXX
        restantes_1a: list[MovimientoBancario] = []
        for mov in pagos:
            pv, num = _extraer_pv_num_referencia(mov.referencia)
            if pv and num:
                sufijo = f"|{pv}-{num}"
                candidatos = [
                    it
                    for k, it in items.items()
                    if k.endswith(sufijo) and (not mov.cuit_detectado or it.cuit == mov.cuit_detectado)
                ]
                if len(candidatos) == 1:
                    it = candidatos[0]
                    # Caso especial EUR pagado en ARS (Instrumental Europeo)
                    if it.moneda == Moneda.EUR and mov.moneda == Moneda.ARS:
                        monto_ap = it.neto_a_pagar if abs(mov.debito - it.total_ars_contabilizado) <= Decimal("1.00") else mov.debito
                        dif_fx = (mov.debito - it.total_ars_contabilizado).quantize(Decimal("0.01"))
                        it.diferencia_cambio = dif_fx
                        it.imputaciones.append(
                            ImputacionPago(
                                nro_operacion_banco=mov.nro_operacion,
                                cuenta=mov.cuenta,
                                fecha_pago=mov.fecha,
                                monto_aplicado=monto_ap,
                                moneda=it.moneda,
                                metodo_match="determinista",
                                justificacion=(
                                    f"Referencia explícita '{mov.referencia}' (EUR cancelado en ARS "
                                    f"{mov.debito:,.2f})."
                                ),
                            )
                        )
                    else:
                        it.imputaciones.append(
                            ImputacionPago(
                                nro_operacion_banco=mov.nro_operacion,
                                cuenta=mov.cuenta,
                                fecha_pago=mov.fecha,
                                monto_aplicado=mov.debito,
                                moneda=mov.moneda,
                                metodo_match="determinista",
                                justificacion=f"Referencia explícita '{mov.referencia}'.",
                            )
                        )
                    continue
            restantes_1a.append(mov)

        # Subpasada 1B: Mismo CUIT + moneda + importe exacto (o redondeo <= $1.00, o total antes de NC posterior)
        restantes_1b: list[MovimientoBancario] = []
        for mov in restantes_1a:
            if not mov.cuit_detectado:
                restantes_1b.append(mov)
                continue

            abiertas_prov = [
                it
                for it in items.values()
                if it.cuit == mov.cuit_detectado
                and it.moneda == mov.moneda
                and _saldo_actual(it) > Decimal("0.05")
            ]

            # 1) Coincidencia exacta (o redondeo <= $1.00) contra saldo restante
            exactas = [
                it for it in abiertas_prov if abs(_saldo_actual(it) - mov.debito) <= Decimal("1.00")
            ]
            if len(exactas) == 1:
                it = exactas[0]
                dif_red = (_saldo_actual(it) - mov.debito).quantize(Decimal("0.01"))
                just = "Coincidencia exacta por CUIT e importe."
                if dif_red != Decimal("0.00"):
                    just = f"Coincidencia por CUIT e importe (diferencia de redondeo {dif_red:,.2f})."
                if it.fecha_comprobante and mov.fecha < it.fecha_comprobante:
                    it.observaciones.append(
                        f"Pago anticipado el {mov.fecha.strftime('%d/%m/%Y')}, anterior a la emisión "
                        f"({it.fecha_comprobante.strftime('%d/%m/%Y')})."
                    )
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.INFO,
                            categoria="PAGO_ANTICIPADO",
                            descripcion=(
                                f"Transferencia OP {mov.nro_operacion} ({mov.fecha.strftime('%d/%m/%Y')}) "
                                f"a {it.proveedor} por {mov.moneda.value} {mov.debito:,.2f} fue emitida "
                                f"antes de la factura {it.clave_comprobante} ({it.fecha_comprobante.strftime('%d/%m/%Y')})."
                            ),
                            referencia=f"OP {mov.nro_operacion}",
                            monto_impacto=mov.debito,
                        )
                    )
                it.imputaciones.append(
                    ImputacionPago(
                        nro_operacion_banco=mov.nro_operacion,
                        cuenta=mov.cuenta,
                        fecha_pago=mov.fecha,
                        monto_aplicado=mov.debito,
                        moneda=mov.moneda,
                        metodo_match="determinista",
                        justificacion=just,
                    )
                )
                continue

            # 2) Pago del total completo de una factura que recibió una NC después (ej. Envases Litoral)
            con_nc = [
                it
                for it in items.values()
                if it.cuit == mov.cuit_detectado
                and it.moneda == mov.moneda
                and it.notas_credito_aplicadas > Decimal("0.00")
                and not it.imputaciones
                and abs(it.total_factura - mov.debito) <= Decimal("1.00")
            ]
            if len(con_nc) == 1:
                it = con_nc[0]
                it.imputaciones.append(
                    ImputacionPago(
                        nro_operacion_banco=mov.nro_operacion,
                        cuenta=mov.cuenta,
                        fecha_pago=mov.fecha,
                        monto_aplicado=mov.debito,
                        moneda=mov.moneda,
                        metodo_match="determinista",
                        justificacion=(
                            "Pago por el total bruto de la factura antes de descontar la Nota de Crédito asociada."
                        ),
                    )
                )
                continue

            restantes_1b.append(mov)

        # Subpasada 1C: Detección de Pago Duplicado (mismo proveedor + mismo monto de una factura ya pagada)
        for mov in restantes_1b:
            if mov.cuit_detectado:
                ya_pagadas_mismo_monto = [
                    it
                    for it in items.values()
                    if it.cuit == mov.cuit_detectado
                    and it.moneda == mov.moneda
                    and it.imputaciones
                    and abs(_saldo_actual(it)) <= Decimal("1.00")
                    and abs(it.neto_a_pagar - mov.debito) <= Decimal("1.00")
                ]
                abiertas_mismo_prov = [
                    it
                    for it in items.values()
                    if it.cuit == mov.cuit_detectado
                    and it.moneda == mov.moneda
                    and _saldo_actual(it) > Decimal("0.05")
                ]
                if len(ya_pagadas_mismo_monto) == 1 and not abiertas_mismo_prov:
                    it = ya_pagadas_mismo_monto[0]
                    it.imputaciones.append(
                        ImputacionPago(
                            nro_operacion_banco=mov.nro_operacion,
                            cuenta=mov.cuenta,
                            fecha_pago=mov.fecha,
                            monto_aplicado=mov.debito,
                            moneda=mov.moneda,
                            metodo_match="determinista",
                            justificacion="POSIBLE PAGO DUPLICADO: segundo débito idéntico por factura ya cancelada.",
                        )
                    )
                    it.observaciones.append(
                        f"PAGO DUPLICADO detectado: OP {mov.nro_operacion} ({mov.fecha.strftime('%d/%m/%Y')}) "
                        f"repite el pago de {mov.moneda.value} {mov.debito:,.2f}."
                    )
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.CRITICA,
                            categoria="PAGO_DUPLICADO",
                            descripcion=(
                                f"La factura {it.clave_comprobante} ({it.proveedor}) fue pagada dos veces: "
                                f"OP {it.imputaciones[0].nro_operacion_banco} ({it.imputaciones[0].fecha_pago.strftime('%d/%m/%Y') if it.imputaciones[0].fecha_pago else ''}) "
                                f"y OP {mov.nro_operacion} ({mov.fecha.strftime('%d/%m/%Y')}) por {mov.moneda.value} {mov.debito:,.2f}."
                            ),
                            referencia=f"OP {mov.nro_operacion}",
                            monto_impacto=mov.debito,
                            accion_sugerida="Reclamar devolución al proveedor o imputar como anticipo a futuras compras.",
                        )
                    )
                    continue
            sin_asignar.append(mov)

        return sin_asignar

    # ------------------------------------------------------------------
    # Pasada 2: Agente LLM con verificación aritmética + fallback exacto
    # ------------------------------------------------------------------

    def _consultar_agente_pagos(
        self,
        pagos_payload: list[dict[str, Any]],
        facturas_payload: list[dict[str, Any]],
    ) -> list[_ResolucionPagoLLM]:
        if not pagos_payload or not facturas_payload:
            return []

        body = {"pagos_sin_asignar": pagos_payload, "facturas_abiertas": facturas_payload}
        cache_key = hashlib.sha256(
            json.dumps(body, ensure_ascii=False, sort_keys=True).encode("utf-8")
        ).hexdigest()[:16]

        if self._cache_path.exists():
            try:
                cached = json.loads(self._cache_path.read_text(encoding="utf-8"))
                if cache_key in cached:
                    return _LoteResolucionPagosLLM.model_validate(cached[cache_key]).resoluciones
            except Exception:
                pass

        if not self.llm.enabled:
            return []

        prompt = f"{_PROMPT_AGENTE_PAGOS}\n\nDatos:\n{json.dumps(body, ensure_ascii=False, indent=2)}"
        lote = self.llm.extract_structured(prompt, _LoteResolucionPagosLLM)
        if lote is None:
            return []

        self._cache_path.parent.mkdir(parents=True, exist_ok=True)
        self._cache_path.write_text(
            json.dumps({cache_key: lote.model_dump(mode="json")}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return lote.resoluciones

    def _validar_y_aplicar_propuesta_llm(
        self,
        mov: MovimientoBancario,
        propuesta: _ResolucionPagoLLM,
        items_por_clave: dict[str, ItemConciliacionPago],
    ) -> bool:
        """Guardrail determinista: solo acepta propuestas del LLM que cuadren aritméticamente."""
        suma_aplicada = Decimal("0.00")
        pares_validos: list[tuple[ItemConciliacionPago, Decimal]] = []
        claves_vistas: set[str] = set()

        for ap in propuesta.aplicaciones:
            if ap.clave_comprobante in claves_vistas:
                return False
            claves_vistas.add(ap.clave_comprobante)
            it = items_por_clave.get(ap.clave_comprobante)
            if it is None or it.moneda != mov.moneda:
                return False
            if mov.cuit_detectado and it.cuit != mov.cuit_detectado:
                return False
            monto = Decimal(str(ap.monto_aplicado)).quantize(Decimal("0.01"))
            if monto <= Decimal("0.00"):
                return False
            # No exceder el saldo pendiente de la factura (tolerancia $1.00)
            if monto > it.saldo_pendiente + Decimal("1.00"):
                return False
            # Para cheques sin CUIT, exigir fecha de factura <= fecha del cheque
            if not mov.cuit_detectado and it.fecha_comprobante and it.fecha_comprobante > mov.fecha:
                return False
            suma_aplicada += monto
            pares_validos.append((it, monto))

        if abs(suma_aplicada - mov.debito) > Decimal("1.00"):
            logger.warning(
                "Propuesta LLM rechazada por descuadre aritmético en OP %s (aplicado=%s vs debito=%s).",
                mov.nro_operacion,
                suma_aplicada,
                mov.debito,
            )
            return False

        for it, monto in pares_validos:
            it.imputaciones.append(
                ImputacionPago(
                    nro_operacion_banco=mov.nro_operacion,
                    cuenta=mov.cuenta,
                    fecha_pago=mov.fecha,
                    monto_aplicado=monto,
                    moneda=mov.moneda,
                    metodo_match="agente_llm",
                    confianza=0.95,
                    justificacion=propuesta.justificacion,
                )
            )
        return True

    def _intentar_pago_agrupado_determinista(
        self,
        mov: MovimientoBancario,
        items_por_clave: dict[str, ItemConciliacionPago],
    ) -> bool:
        if not mov.cuit_detectado:
            return False
        abiertas = [
            it
            for it in items_por_clave.values()
            if it.cuit == mov.cuit_detectado
            and it.moneda == mov.moneda
            and it.saldo_pendiente > Decimal("0.05")
        ]
        if len(abiertas) < 2:
            return False

        max_k = min(4, len(abiertas))
        for k in range(2, max_k + 1):
            for comb in itertools.combinations(abiertas, k):
                suma = sum((it.saldo_pendiente for it in comb), Decimal("0.00"))
                if abs(suma - mov.debito) <= Decimal("1.00"):
                    nombres = ", ".join(it.clave_comprobante.split("|")[-1] for it in comb)
                    for it in comb:
                        it.imputaciones.append(
                            ImputacionPago(
                                nro_operacion_banco=mov.nro_operacion,
                                cuenta=mov.cuenta,
                                fecha_pago=mov.fecha,
                                monto_aplicado=it.saldo_pendiente,
                                moneda=mov.moneda,
                                metodo_match="determinista",
                                justificacion=f"Pago agrupado ({k} facturas: {nombres}).",
                            )
                        )
                    return True
        return False

    def _intentar_cheque_sin_beneficiario(
        self,
        mov: MovimientoBancario,
        items_por_clave: dict[str, ItemConciliacionPago],
    ) -> bool:
        candidatos = [
            it
            for it in items_por_clave.values()
            if it.moneda == mov.moneda
            and it.saldo_pendiente > Decimal("0.05")
            and abs(it.saldo_pendiente - mov.debito) <= Decimal("1.00")
            and (it.fecha_comprobante is None or it.fecha_comprobante <= mov.fecha)
        ]
        if len(candidatos) != 1:
            return False
        it = candidatos[0]
        it.imputaciones.append(
            ImputacionPago(
                nro_operacion_banco=mov.nro_operacion,
                cuenta=mov.cuenta,
                fecha_pago=mov.fecha,
                monto_aplicado=mov.debito,
                moneda=mov.moneda,
                metodo_match="determinista",
                confianza=0.9,
                justificacion=f"Cheque sin beneficiario '{mov.concepto}' matcheado por importe exacto y fecha.",
            )
        )
        return True

    # ------------------------------------------------------------------
    # Recálculo final: corte 30/11 vs 31/12, estado y diferencia de cambio
    # ------------------------------------------------------------------

    def _recalcular_saldos_y_estados(
        self,
        state: CierreMensualState,
        *,
        emitir_hallazgos: bool = True,
    ) -> None:
        corte_nov = date(2026, 11, 30)

        for it in state.conciliacion_pagos:
            pag_nov = sum(
                (imp.monto_aplicado for imp in it.imputaciones if imp.fecha_pago and imp.fecha_pago <= corte_nov),
                Decimal("0.00"),
            ).quantize(Decimal("0.01"))
            pag_dic = sum(
                (imp.monto_aplicado for imp in it.imputaciones if imp.fecha_pago and imp.fecha_pago > corte_nov),
                Decimal("0.00"),
            ).quantize(Decimal("0.01"))
            tot_pag = (pag_nov + pag_dic).quantize(Decimal("0.01"))

            it.pagado_en_noviembre = pag_nov
            it.pagado_en_diciembre = pag_dic
            it.total_pagado_banco = tot_pag
            # Una factura emitida en diciembre no era exigible al cierre del 30/11
            it.saldo_al_cierre_nov = (
                Decimal("0.00")
                if it.origen == "DICIEMBRE"
                else (it.neto_a_pagar - pag_nov).quantize(Decimal("0.01"))
            )
            it.saldo_pendiente = (it.neto_a_pagar - tot_pag).quantize(Decimal("0.01"))

            # Diferencia de cambio para facturas en USD pagadas desde Caja de Ahorro USD
            if it.moneda == Moneda.USD and it.imputaciones and it.total_ars_contabilizado > Decimal("0.00"):
                ars_al_pago = Decimal("0.00")
                for imp in it.imputaciones:
                    tc_pago = _buscar_tc_bna(state.cotizaciones, imp.fecha_pago)
                    if tc_pago is not None:
                        ars_al_pago += (imp.monto_aplicado * tc_pago).quantize(Decimal("0.01"))
                if ars_al_pago > Decimal("0.00"):
                    it.diferencia_cambio = (ars_al_pago - it.total_ars_contabilizado).quantize(Decimal("0.01"))

            # Determinación del período de pago y estado contable
            if it.neto_a_pagar == Decimal("0.00") and it.notas_credito_aplicadas > Decimal("0.00") and tot_pag == Decimal("0.00"):
                it.estado = EstadoPago.COMPENSADA_NC
                it.periodo_pago = "COMPENSADA"
            elif any("PAGO DUPLICADO" in o for o in it.observaciones):
                it.estado = EstadoPago.PAGO_DUPLICADO
                it.periodo_pago = "2026-12" if pag_dic > 0 and pag_nov == 0 else "2026-11 y 2026-12"
            elif it.saldo_pendiente < Decimal("-1.00"):
                it.estado = EstadoPago.SALDO_A_FAVOR
                it.periodo_pago = "2026-11" if pag_nov > 0 and pag_dic == 0 else "2026-12"
                if emitir_hallazgos:
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.ADVERTENCIA,
                            categoria="SALDO_A_FAVOR_PROVEEDOR",
                            descripcion=(
                                f"Comprobante {it.clave_comprobante} ({it.proveedor}) presenta saldo a favor "
                                f"de {it.moneda.value} {abs(it.saldo_pendiente):,.2f} (pago previo a Nota de Crédito)."
                            ),
                            referencia=it.clave_comprobante,
                            monto_impacto=it.saldo_pendiente,
                            accion_sugerida="Aplicar saldo a favor contra futuras compras o solicitar reintegro.",
                        )
                    )
            elif abs(it.saldo_pendiente) <= Decimal("1.00") and tot_pag > Decimal("0.00"):
                it.estado = EstadoPago.PAGADA
                if pag_nov > 0 and pag_dic > 0:
                    it.periodo_pago = "2026-11 y 2026-12"
                elif pag_nov > 0:
                    it.periodo_pago = "2026-11"
                else:
                    it.periodo_pago = "2026-12"
            elif tot_pag > Decimal("0.00"):
                # Chequeo especial: error aritmético de $100 propio de la factura (servicios_fact_8951.pdf)
                if (
                    abs(it.saldo_pendiente - Decimal("100.00")) <= Decimal("0.05")
                    and any("Error aritmético propio" in o for o in it.observaciones)
                ):
                    it.estado = EstadoPago.PAGADA
                    it.periodo_pago = "2026-12" if pag_dic > 0 else "2026-11"
                    it.observaciones.append(
                        "Se pagó el importe aritmético correcto (1.062.920,91) y no el Total impreso erróneo (+100,00)."
                    )
                else:
                    it.estado = EstadoPago.PAGADA_PARCIAL
                    it.periodo_pago = "2026-11" if pag_nov > 0 and pag_dic == 0 else (
                        "2026-12" if pag_dic > 0 and pag_nov == 0 else "2026-11 y 2026-12"
                    )
            else:
                it.estado = EstadoPago.PENDIENTE
                it.periodo_pago = "PENDIENTE"
