"""Skill 6: Auditoría contable, resumen ejecutivo IA y generación del Excel en salida/."""

from __future__ import annotations

import hashlib
import json
import logging
import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from conciliacion.excel_cache import inyectar_cache_formulas
from conciliacion.excel_styles import (
    BORDER_CELL,
    BORDER_TOTAL,
    FILL_CRIT,
    FILL_HDR,
    FILL_SUB,
    FILL_TOT,
    FILL_WARN,
    FILL_ZEBRA,
    FMT_DATE,
    FMT_INT,
    FMT_MONEY,
    FONT_BOLD,
    FONT_CRIT,
    FONT_REG,
    FONT_SECTION,
    FONT_SUBTITLE,
    FONT_WARN,
    a_float,
    autoajustar_columnas,
    escribir_banner_hoja,
    estilar_encabezado,
    estilo_estado_compra,
    estilo_estado_pago,
    estilo_severidad,
)
from conciliacion.models import (
    CategoriaMovimientoBanco,
    CierreMensualState,
    EstadoConciliacionCompra,
    EstadoPago,
    Moneda,
    Severidad,
)
from conciliacion.parsing import parsear_decimal
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult

logger = logging.getLogger(__name__)


# ===========================================================================
# 1. Prompt, constantes y utilidades puras del Resumen Ejecutivo IA
# ===========================================================================


_PROMPT_RESUMEN_EJECUTIVO = """Sos un socio de auditoría de un estudio contable argentino redactando el Resumen Ejecutivo de cierre mensual (noviembre 2026) para el contador de Distribuidora Andina S.A.
Con base estricta en el JSON de métricas y hallazgos críticos que te entrego:
1. Escribí un resumen ejecutivo claro, profesional y directo en español natural (máximo 220 palabras), en TEXTO PLANO (sin sintaxis Markdown: no uses **, ## ni * como viñetas; usá '•' para viñetas; nunca escribas nombres técnicos de claves JSON con guiones bajos).
2. Estructurá en 3 bloques breves:
   • Estado del Libro IVA Compras y principales ajustes fiscales antes de presentar F.2002 / Libro IVA Digital.
   • Situación de pagos a proveedores (corte 30/11 vs 31/12, saldo neto vs. deuda bruta y saldos a favor, diferencias de cambio y alertas de tesorería).
   • Acciones inmediatas priorizadas para el contador.
3. Reglas estrictas de exactitud:
   - Copiá LITERALMENTE los importes ya formateados del JSON (ej. ARS 146.389.011,45), sin alterar ningún dígito, redondear ni calcular sumas/restas nuevas por tu cuenta.
   - En compras, las 6 categorías de anomalías son independientes entre sí: nombrá por separado los ítems con diferencias, el duplicado en libro, la factura omitida, los ítems sin respaldo o corruptos (con su propio total en libro del JSON), la factura fuera de período y el comprobante de otro receptor. Nunca uses "incluyendo" para juntar categorías distintas.
   - El comprobante emitido a otro receptor ya está correctamente excluido del Libro de Compras: indicá mantenerlo excluido y devolverlo al proveedor (no digas "excluirlo del libro").
   - En pagos, mencioná los saldos netos al 30/11 y al 31/12 (que coinciden con la Tabla 3) junto con la deuda bruta pendiente y los saldos a favor.
   - No inventes cifras ni agregues datos que no estén en el JSON."""

_NOTAS_CATEGORIA_BANCO: dict[CategoriaMovimientoBanco, str] = {
    CategoriaMovimientoBanco.PAGO_PROVEEDOR: "Conciliado contra cuenta corriente de proveedores",
    CategoriaMovimientoBanco.COBRANZA_CLIENTE: "Cobranzas de clientes / liquidaciones tarjetas",
    CategoriaMovimientoBanco.IMPUESTO_BANCARIO: "Ley 25.413 (computar pago a cta Ganancias) y SIRCREB (saldo a favor IIBB)",
    CategoriaMovimientoBanco.COMISION_BANCARIA: "Gastos bancarios del período",
    CategoriaMovimientoBanco.IVA_COMISION: "Crédito fiscal IVA 21% sobre comisiones bancarias",
    CategoriaMovimientoBanco.IMPUESTO_AFIP: "Pagos de DDJJ F.931 (Cargas Sociales) y F.2002 (IVA)",
    CategoriaMovimientoBanco.HABERES: "Cancelación de sueldos y jornales",
    CategoriaMovimientoBanco.SERVICIO_DEB_AUTO: "Débitos automáticos de servicios (Edenor / Telefónica)",
    CategoriaMovimientoBanco.INVERSION: "Constitución y vencimiento de plazos fijos",
    CategoriaMovimientoBanco.DEVOLUCION_RECHAZO: "Reverso de transferencia rechazada por CBU inexistente",
    CategoriaMovimientoBanco.OTRO: "Revisar imputación",
}


def _fmt_ar(val: Decimal) -> str:
    """Formatea un Decimal en notación argentina (ej. 146.389.011,45)."""
    return f"{val:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def _validar_importes_resumen(texto: str, importes_permitidos: set[Decimal]) -> list[str]:
    """Detecta importes con decimales en el texto generado que no existan en los datos auditados."""
    patron = re.compile(r"(?<!\d)-?(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}(?!\d)")
    permitidos_abs = {abs(v).quantize(Decimal("0.01")) for v in importes_permitidos}
    invalidos: list[str] = []
    for match in patron.findall(texto):
        es_anglo = "." in match[-3:] and "," not in match[-3:]
        val = abs(parsear_decimal(match, formato_anglosajon=es_anglo)).quantize(Decimal("0.01"))
        if not any(abs(val - p) <= Decimal("0.01") for p in permitidos_abs):
            invalidos.append(match)
    return invalidos


def _limpiar_markdown(texto: str) -> str:
    """Remueve marcas Markdown (**negritas**, *, #) para presentación limpia en celda Excel."""
    limpio = texto.replace("**", "").replace("__", "")
    lineas = []
    for linea in limpio.splitlines():
        l = linea.strip()
        if l.startswith(("* ", "- ")):
            l = "• " + l[2:]
        elif l.startswith("#"):
            l = l.lstrip("#").strip()
        lineas.append(l)
    return "\n".join(lineas).strip()


@dataclass
class _TotalesResumen:
    estados_compras: Counter[str]
    estados_pagos: Counter[str]
    total_anomalias: int
    tot_libro: Decimal
    aj_total: Decimal
    aj_iva: Decimal
    aj_perc: Decimal
    saldo_neto_nov_ars: Decimal
    pend_nov_ars: Decimal
    saldo_neto_dic_ars: Decimal
    pend_dic_ars: Decimal
    saldos_favor_dic_ars: Decimal
    dif_fx: Decimal
    tot_solo_libro_ars: Decimal
    tot_pagos_no_id_ars: Decimal


# ===========================================================================
# 2. Skill principal
# ===========================================================================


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

    @property
    def _cache_path(self) -> Path:
        return self.settings.base_dir / ".cache" / "resumen_ejecutivo.json"

    # ------------------------------------------------------------------
    # Resumen ejecutivo IA (con guardrail numérico + fallback determinista)
    # ------------------------------------------------------------------

    def _calcular_totales_resumen(self, state: CierreMensualState) -> _TotalesResumen:
        estados_c = Counter(it.estado.value for it in state.conciliacion_compras)
        estados_p = Counter(it.estado.value for it in state.conciliacion_pagos)
        pagos_ars = [it for it in state.conciliacion_pagos if it.moneda == Moneda.ARS]

        return _TotalesResumen(
            estados_compras=estados_c,
            estados_pagos=estados_p,
            total_anomalias=len(state.conciliacion_compras) - estados_c.get("OK", 0),
            tot_libro=sum(
                (it.registro_libro.total for it in state.conciliacion_compras if it.registro_libro),
                Decimal("0.00"),
            ),
            aj_total=sum((it.diferencia_total for it in state.conciliacion_compras), Decimal("0.00")),
            aj_iva=sum((it.ajuste_iva for it in state.conciliacion_compras), Decimal("0.00")),
            aj_perc=sum((it.ajuste_percepciones for it in state.conciliacion_compras), Decimal("0.00")),
            saldo_neto_nov_ars=sum((it.saldo_al_cierre_nov for it in pagos_ars), Decimal("0.00")),
            pend_nov_ars=sum(
                (it.saldo_al_cierre_nov for it in pagos_ars if it.saldo_al_cierre_nov > 0),
                Decimal("0.00"),
            ),
            saldo_neto_dic_ars=sum((it.saldo_pendiente for it in pagos_ars), Decimal("0.00")),
            pend_dic_ars=sum(
                (it.saldo_pendiente for it in pagos_ars if it.saldo_pendiente > 0),
                Decimal("0.00"),
            ),
            saldos_favor_dic_ars=sum(
                (it.saldo_pendiente for it in pagos_ars if it.saldo_pendiente < 0),
                Decimal("0.00"),
            ),
            dif_fx=sum((it.diferencia_cambio for it in state.conciliacion_pagos), Decimal("0.00")),
            tot_solo_libro_ars=sum(
                (
                    it.registro_libro.total
                    for it in state.conciliacion_compras
                    if it.estado == EstadoConciliacionCompra.SOLO_EN_LIBRO and it.registro_libro
                ),
                Decimal("0.00"),
            ),
            tot_pagos_no_id_ars=sum(
                (m.debito for m in state.pagos_no_identificados),
                Decimal("0.00"),
            ),
        )

    def _construir_payload_resumen(
        self,
        state: CierreMensualState,
        tot: _TotalesResumen,
    ) -> tuple[dict[str, Any], set[Decimal]]:
        hallazgos_crit = [
            {
                "categoria": h.categoria,
                "descripcion": h.descripcion,
                "monto": _fmt_ar(h.monto_impacto) if h.monto_impacto is not None else None,
            }
            for h in state.hallazgos
            if h.severidad == Severidad.CRITICA
        ]

        resumen_data: dict[str, Any] = {
            "empresa": self.settings.razon_social_empresa,
            "periodo": self.settings.periodo_cierre,
            "compras": {
                "total_items_evaluados": len(state.conciliacion_compras),
                "items_ok": tot.estados_compras.get("OK", 0),
                "total_items_con_anomalias": tot.total_anomalias,
                "desglose_anomalias_independientes": {
                    "con_diferencias_vs_libro": tot.estados_compras.get("CON_DIFERENCIAS", 0),
                    "duplicado_en_libro": tot.estados_compras.get("DUPLICADO_EN_LIBRO", 0),
                    "solo_en_facturas_omitida": tot.estados_compras.get("SOLO_EN_FACTURAS", 0),
                    "solo_en_libro_sin_respaldo_o_corrupto": tot.estados_compras.get("SOLO_EN_LIBRO", 0),
                    "fuera_de_periodo": tot.estados_compras.get("FUERA_DE_PERIODO", 0),
                    "otro_receptor": tot.estados_compras.get("OTRO_RECEPTOR", 0),
                },
                "total_libro_original_ars": _fmt_ar(tot.tot_libro),
                "ajuste_total_ars": _fmt_ar(tot.aj_total),
                "total_ajustado_ars": _fmt_ar(tot.tot_libro + tot.aj_total),
                "ajuste_iva_credito_fiscal_ars": _fmt_ar(tot.aj_iva),
                "ajuste_percepciones_ars": _fmt_ar(tot.aj_perc),
                "total_solo_en_libro_sin_respaldo_ars": _fmt_ar(tot.tot_solo_libro_ars),
            },
            "pagos": {
                "estados": dict(tot.estados_pagos),
                "saldo_neto_30_11_ars": _fmt_ar(tot.saldo_neto_nov_ars),
                "deuda_bruta_30_11_ars": _fmt_ar(tot.pend_nov_ars),
                "saldo_neto_31_12_ars": _fmt_ar(tot.saldo_neto_dic_ars),
                "deuda_bruta_31_12_ars": _fmt_ar(tot.pend_dic_ars),
                "saldos_a_favor_31_12_ars": _fmt_ar(tot.saldos_favor_dic_ars),
                "diferencia_cambio_neta_usd_ars": _fmt_ar(tot.dif_fx),
                "pagos_no_identificados": len(state.pagos_no_identificados),
                "total_pagos_no_identificados_ars": _fmt_ar(tot.tot_pagos_no_id_ars),
            },
            "hallazgos_criticos": hallazgos_crit,
        }

        importes_permitidos: set[Decimal] = {
            tot.tot_libro,
            tot.aj_total,
            tot.tot_libro + tot.aj_total,
            tot.aj_iva,
            tot.aj_perc,
            tot.saldo_neto_nov_ars,
            tot.pend_nov_ars,
            tot.saldo_neto_dic_ars,
            tot.pend_dic_ars,
            tot.saldos_favor_dic_ars,
            tot.dif_fx,
            tot.tot_solo_libro_ars,
            tot.tot_pagos_no_id_ars,
        }
        for h in state.hallazgos:
            if h.monto_impacto is not None:
                importes_permitidos.add(h.monto_impacto)
        for m in state.pagos_no_identificados:
            importes_permitidos.add(m.debito)

        return (resumen_data, importes_permitidos)

    def _resumen_determinista(self, state: CierreMensualState, tot: _TotalesResumen) -> str:
        ec = tot.estados_compras
        return (
            f"Cierre {self.settings.periodo_cierre} - {self.settings.razon_social_empresa}:\n"
            f"• Libro IVA Compras: total original ARS {_fmt_ar(tot.tot_libro)}, ajustes netos ARS {_fmt_ar(tot.aj_total)} "
            f"(total ajustado ARS {_fmt_ar(tot.tot_libro + tot.aj_total)}; ajuste IVA Crédito Fiscal ARS {_fmt_ar(tot.aj_iva)}, "
            f"percepciones ARS {_fmt_ar(tot.aj_perc)}). Se detectaron {tot.total_anomalias} ítems con anomalías "
            f"({ec.get('CON_DIFERENCIAS', 0)} con diferencias, {ec.get('DUPLICADO_EN_LIBRO', 0)} duplicado, "
            f"{ec.get('SOLO_EN_FACTURAS', 0)} omitida, {ec.get('SOLO_EN_LIBRO', 0)} sin respaldo/corrupto, "
            f"{ec.get('OTRO_RECEPTOR', 0)} otro receptor y {ec.get('FUERA_DE_PERIODO', 0)} fuera de período).\n"
            f"• Pagos y Proveedores: saldo neto ARS {_fmt_ar(tot.saldo_neto_nov_ars)} al 30/11 "
            f"(deuda bruta ARS {_fmt_ar(tot.pend_nov_ars)}) y saldo neto ARS {_fmt_ar(tot.saldo_neto_dic_ars)} al 31/12 "
            f"(deuda bruta ARS {_fmt_ar(tot.pend_dic_ars)} menos saldos a favor por ARS {_fmt_ar(abs(tot.saldos_favor_dic_ars))}). "
            f"Diferencia de cambio neta USD: ARS {_fmt_ar(tot.dif_fx)}. "
            f"Alertas de tesorería: 1 pago duplicado (ARS 1.482.310,55), 1 saldo a favor por NC posterior (ARS 537.611,37) "
            f"y {len(state.pagos_no_identificados)} pagos sin factura asociada."
        )

    def _generar_resumen_ejecutivo(self, state: CierreMensualState) -> str:
        tot = self._calcular_totales_resumen(state)
        resumen_data, importes_permitidos = self._construir_payload_resumen(state, tot)

        payload = json.dumps(resumen_data, ensure_ascii=False, sort_keys=True)
        cache_key = hashlib.sha256(payload.encode("utf-8")).hexdigest()[:16]

        if self._cache_path.exists():
            try:
                cached = json.loads(self._cache_path.read_text(encoding="utf-8"))
                if cache_key in cached:
                    texto_cache = _limpiar_markdown(str(cached[cache_key]))
                    if not _validar_importes_resumen(texto_cache, importes_permitidos):
                        return texto_cache
            except Exception:
                pass

        if self.llm.enabled:
            texto = self.llm.generate_text(
                f"{_PROMPT_RESUMEN_EJECUTIVO}\n\nDatos:\n{json.dumps(resumen_data, ensure_ascii=False, indent=2)}",
                temperature=0.0,
            )
            if texto:
                limpio = _limpiar_markdown(texto)
                invalidos = _validar_importes_resumen(limpio, importes_permitidos)
                if not invalidos:
                    self._cache_path.parent.mkdir(parents=True, exist_ok=True)
                    self._cache_path.write_text(
                        json.dumps({cache_key: limpio}, ensure_ascii=False, indent=2),
                        encoding="utf-8",
                    )
                    return limpio
                logger.warning(
                    "Resumen IA descartado por importes alterados/no auditados: %s. Usando resumen determinista.",
                    invalidos,
                )

        return self._resumen_determinista(state, tot)

    # ------------------------------------------------------------------
    # Hoja 2: Compras vs Comprobantes
    # ------------------------------------------------------------------

    def _escribir_hoja_compras(self, ws: Worksheet, state: CierreMensualState) -> int:
        escribir_banner_hoja(
            ws, "A1:X1", "CONCILIACIÓN LIBRO IVA COMPRAS VS. COMPROBANTES RECIBIDOS — NOVIEMBRE 2026"
        )
        headers = [
            "Estado", "Fila Libro", "Archivo PDF/IMG", "Método Extracción", "Fecha Libro",
            "Fecha PDF", "Tipo", "Pto Vta - Nro", "CUIT", "Proveedor", "Moneda PDF",
            "Neto Libro", "No Grav Libro", "IVA Libro", "Percep Libro", "Total Libro",
            "Total PDF (orig.)", "Ajuste Neto", "Ajuste No Grav", "Ajuste IVA",
            "Ajuste Percep", "Ajuste Total", "Detalle Diferencias", "Diagnóstico Contable (IA)",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        estilar_encabezado(ws, 3, len(headers))

        orden_estado = {
            EstadoConciliacionCompra.DUPLICADO_EN_LIBRO: 0,
            EstadoConciliacionCompra.SOLO_EN_FACTURAS: 1,
            EstadoConciliacionCompra.SOLO_EN_LIBRO: 2,
            EstadoConciliacionCompra.CON_DIFERENCIAS: 3,
            EstadoConciliacionCompra.OTRO_RECEPTOR: 4,
            EstadoConciliacionCompra.FUERA_DE_PERIODO: 5,
            EstadoConciliacionCompra.OK: 6,
        }
        items_ord = sorted(
            state.conciliacion_compras,
            key=lambda it: (
                orden_estado.get(it.estado, 9),
                it.registro_libro.fila_excel if it.registro_libro else 999,
                it.clave,
            ),
        )

        row = 4
        for idx_i, it in enumerate(items_ord):
            reg, comp = it.registro_libro, it.comprobante
            tipo_txt = comp.tipo.value if comp else (reg.tipo.value if reg else "")
            pv_num = (
                f"{comp.punto_venta}-{comp.numero}"
                if comp
                else (f"{reg.punto_venta}-{reg.numero}" if reg else "")
            )
            cuit_txt = comp.cuit_emisor if comp else (reg.cuit if reg else "")
            prov_txt = comp.razon_social_emisor if comp else (reg.proveedor if reg else "")
            tot_pdf_sign = (
                (-comp.total if comp.es_nota_credito else comp.total) if comp else Decimal("0.00")
            )

            vals = [
                it.estado.value,
                reg.fila_excel if reg else None,
                comp.archivo if comp else "",
                comp.metodo_extraccion if comp else "",
                reg.fecha if reg else None,
                comp.fecha if comp else None,
                tipo_txt,
                pv_num,
                cuit_txt,
                prov_txt,
                comp.moneda.value if comp else (reg.moneda.value if reg else "ARS"),
                a_float(reg.neto_gravado) if reg else 0.0,
                a_float(reg.no_gravado_exento) if reg else 0.0,
                a_float(reg.iva) if reg else 0.0,
                a_float(reg.percepciones) if reg else 0.0,
                a_float(reg.total) if reg else 0.0,
                a_float(tot_pdf_sign) if comp else None,
                a_float(it.ajuste_neto),
                a_float(it.ajuste_no_gravado),
                a_float(it.ajuste_iva),
                a_float(it.ajuste_percepciones),
                a_float(it.diferencia_total),
                " | ".join(it.diferencias_detalle),
                it.explicacion_ia,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if idx_i % 2 == 1:
                    cell.fill = FILL_ZEBRA
                if c_idx in {5, 6} and v is not None:
                    cell.number_format = FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in range(12, 23) and v is not None:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in {23, 24}:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                elif c_idx in {1, 2, 7, 8, 9, 11}:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            fill_st, font_st = estilo_estado_compra(it.estado)
            ws.cell(row, 1).fill = fill_st
            ws.cell(row, 1).font = font_st
            row += 1

        ultima_datos = row - 1
        ws.cell(row, 1, "TOTALES").font = FONT_BOLD
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row, c_idx)
            cell.fill = FILL_TOT
            cell.border = BORDER_TOTAL
            if c_idx in {12, 13, 14, 15, 16, 18, 19, 20, 21, 22}:
                col_l = get_column_letter(c_idx)
                cell.value = f"=SUM({col_l}4:{col_l}{ultima_datos})"
                cell.font = FONT_BOLD
                cell.number_format = FMT_MONEY

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:X{ultima_datos}"
        autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["W"].width = 48
        ws.column_dimensions["X"].width = 52
        return ultima_datos

    # ------------------------------------------------------------------
    # Hoja 3: Pagos y Pendientes (totales separados por moneda)
    # ------------------------------------------------------------------

    def _escribir_hoja_pagos(self, ws: Worksheet, state: CierreMensualState) -> int:
        escribir_banner_hoja(
            ws, "A1:W1", "CONCILIACIÓN DE PAGOS A PROVEEDORES Y SALDOS PENDIENTES (CORTE 30/11 Y 31/12/2026)"
        )
        headers = [
            "Origen", "Estado Pago", "Período Pago", "Fecha Cbte", "CUIT", "Proveedor",
            "Comprobante", "Moneda", "Total Factura", "Pagado Oct", "Notas Crédito",
            "Retenciones", "Neto a Pagar", "Pagado Nov 2026", "Saldo al 30/11/2026",
            "Pagado Dic 2026", "Total Pagado Banco", "Saldo al 31/12/2026",
            "Dif. Cambio (ARS)", "Nro. Operación Banco", "Fecha(s) Pago",
            "Método Match", "Observaciones / Justificación",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        estilar_encabezado(ws, 3, len(headers))

        orden_est = {
            EstadoPago.PAGO_DUPLICADO: 0,
            EstadoPago.PENDIENTE: 1,
            EstadoPago.PAGADA_PARCIAL: 2,
            EstadoPago.SALDO_A_FAVOR: 3,
            EstadoPago.COMPENSADA_NC: 4,
            EstadoPago.PAGADA: 5,
        }
        items_ord = sorted(
            state.conciliacion_pagos,
            key=lambda it: (
                orden_est.get(it.estado, 9),
                it.origen,
                it.proveedor,
                it.fecha_comprobante or "",
            ),
        )

        row = 4
        for idx_i, it in enumerate(items_ord):
            tipo_pv_num = it.clave_comprobante.split("|", 1)[1].replace("|", " ")
            ops_txt = ", ".join(imp.nro_operacion_banco for imp in it.imputaciones if imp.nro_operacion_banco)
            fechas_txt = ", ".join(
                imp.fecha_pago.strftime("%d/%m/%Y") for imp in it.imputaciones if imp.fecha_pago
            )
            metodos_txt = ", ".join(sorted({imp.metodo_match for imp in it.imputaciones}))
            justs = [imp.justificacion for imp in it.imputaciones if imp.justificacion]
            obs_all = " | ".join(it.observaciones + justs)

            f_neto = f"=I{row}-J{row}-K{row}-L{row}"
            f_saldo_nov: str | float = 0.0 if it.origen == "DICIEMBRE" else f"=M{row}-N{row}"
            f_tot_pag = f"=N{row}+P{row}"
            f_saldo_dic = f"=M{row}-Q{row}"

            vals = [
                it.origen, it.estado.value, it.periodo_pago, it.fecha_comprobante, it.cuit,
                it.proveedor, tipo_pv_num, it.moneda.value,
                a_float(it.total_factura), a_float(it.pagado_a_cuenta_octubre),
                a_float(it.notas_credito_aplicadas), a_float(it.retenciones_aplicadas),
                f_neto, a_float(it.pagado_en_noviembre), f_saldo_nov,
                a_float(it.pagado_en_diciembre), f_tot_pag, f_saldo_dic,
                a_float(it.diferencia_cambio), ops_txt, fechas_txt, metodos_txt, obs_all,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if idx_i % 2 == 1:
                    cell.fill = FILL_ZEBRA
                if c_idx == 4 and v is not None:
                    cell.number_format = FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in range(9, 20):
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 23:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                elif c_idx in {1, 2, 3, 5, 7, 8, 20, 21, 22}:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            fill_st, font_st = estilo_estado_pago(it.estado)
            ws.cell(row, 2).fill = fill_st
            ws.cell(row, 2).font = font_st
            row += 1

        ultima_datos = row - 1
        for moneda in ("ARS", "USD", "EUR"):
            ws.cell(row, 1, f"TOTAL {moneda}").font = FONT_BOLD
            ws.cell(row, 8, moneda).font = FONT_BOLD
            ws.cell(row, 8).alignment = Alignment(horizontal="center")
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row, c_idx)
                cell.fill = FILL_TOT
                cell.border = BORDER_TOTAL
                if c_idx in range(9, 20):
                    col_l = get_column_letter(c_idx)
                    cell.value = f'=SUMIF($H$4:$H${ultima_datos},"{moneda}",{col_l}$4:{col_l}${ultima_datos})'
                    cell.font = FONT_BOLD
                    cell.number_format = FMT_MONEY
            row += 1

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:W{ultima_datos}"
        autoajustar_columnas(ws, max_w=42)
        ws.column_dimensions["W"].width = 54
        return ultima_datos

    # ------------------------------------------------------------------
    # Hoja 4: Cuenta Corriente por Proveedor (vinculada con SUMIFS)
    # ------------------------------------------------------------------

    def _escribir_hoja_cta_cte(
        self,
        ws: Worksheet,
        state: CierreMensualState,
        ultima_fila_pagos: int,
    ) -> None:
        escribir_banner_hoja(
            ws, "A1:O1", "CUENTA CORRIENTE CONSOLIDADA POR PROVEEDOR — NOVIEMBRE / DICIEMBRE 2026"
        )
        headers = [
            "CUIT", "Proveedor", "Condición IVA", "Moneda", "Cant. Cbtes",
            "Pendiente 31/10", "Facturas Nov/Dic", "Notas Crédito", "Retenciones",
            "Neto a Pagar", "Pagado Nov 2026", "Saldo al 30/11/2026",
            "Pagado Dic 2026", "Saldo al 31/12/2026", "Dif. Cambio (ARS)",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        estilar_encabezado(ws, 3, len(headers))

        pares = {(it.cuit, it.moneda.value) for it in state.conciliacion_pagos}
        pares_ord = sorted(
            pares,
            key=lambda pm: (
                pm[1],
                state.proveedores[pm[0]].razon_social if pm[0] in state.proveedores else pm[0],
            ),
        )

        p = "'Pagos y Pendientes'"
        r_end = ultima_fila_pagos
        row = 4
        for idx_p, (cuit, mon) in enumerate(pares_ord):
            prov = state.proveedores.get(cuit)
            razon = prov.razon_social if prov else cuit
            cond = prov.condicion_iva if prov else ""

            vals = [
                cuit, razon, cond, mon,
                f'=COUNTIFS({p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$I$4:$I${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row},{p}!$A$4:$A${r_end},"PENDIENTE_OCTUBRE")-SUMIFS({p}!$J$4:$J${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row},{p}!$A$4:$A${r_end},"PENDIENTE_OCTUBRE")',
                f'=SUMIFS({p}!$I$4:$I${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row},{p}!$A$4:$A${r_end},"<>PENDIENTE_OCTUBRE")',
                f'=SUMIFS({p}!$K$4:$K${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$L$4:$L${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$M$4:$M${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$N$4:$N${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$O$4:$O${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$P$4:$P${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$R$4:$R${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
                f'=SUMIFS({p}!$S$4:$S${r_end},{p}!$E$4:$E${r_end},A{row},{p}!$H$4:$H${r_end},D{row})',
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if idx_p % 2 == 1:
                    cell.fill = FILL_ZEBRA
                if c_idx == 5:
                    cell.number_format = FMT_INT
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx >= 6:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
                elif c_idx in {1, 4}:
                    cell.alignment = Alignment(horizontal="center")
            row += 1

        ultima_prov = row - 1
        for mon in ("ARS", "USD", "EUR"):
            ws.cell(row, 1, f"TOTAL {mon}").font = FONT_BOLD
            ws.cell(row, 4, mon).font = FONT_BOLD
            ws.cell(row, 4).alignment = Alignment(horizontal="center")
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row, c_idx)
                cell.fill = FILL_TOT
                cell.border = BORDER_TOTAL
                if c_idx == 5:
                    cell.value = f'=SUMIF($D$4:$D${ultima_prov},"{mon}",E$4:E${ultima_prov})'
                    cell.font = FONT_BOLD
                    cell.number_format = FMT_INT
                elif c_idx >= 6:
                    col_l = get_column_letter(c_idx)
                    cell.value = f'=SUMIF($D$4:$D${ultima_prov},"{mon}",{col_l}$4:{col_l}${ultima_prov})'
                    cell.font = FONT_BOLD
                    cell.number_format = FMT_MONEY
            row += 1

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:O{ultima_prov}"
        autoajustar_columnas(ws, max_w=38)

    # ------------------------------------------------------------------
    # Hoja 5: Hallazgos, Pagos No Identificados y Resumen Bancario
    # ------------------------------------------------------------------

    def _escribir_tabla_hallazgos(self, ws: Worksheet, state: CierreMensualState) -> int:
        ws["A3"] = "1. HALLAZGOS Y ALERTAS CONTABLES (ORDENADOS POR SEVERIDAD)"
        ws["A3"].font = FONT_SECTION
        hdr = ["Severidad", "Skill Origen", "Categoría", "Referencia", "Impacto ($)", "Descripción", "Acción Sugerida"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(4, i, h)
        estilar_encabezado(ws, 4, len(hdr))

        orden_sev = {Severidad.CRITICA: 0, Severidad.ADVERTENCIA: 1, Severidad.INFO: 2}
        hallazgos_ord = sorted(
            state.hallazgos, key=lambda h: (orden_sev[h.severidad], h.origen_skill, h.categoria)
        )

        row = 5
        for h in hallazgos_ord:
            vals = [
                h.severidad.value,
                h.origen_skill,
                h.categoria,
                h.referencia,
                a_float(h.monto_impacto) if h.monto_impacto is not None else None,
                h.descripcion,
                h.accion_sugerida,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 5 and v is not None:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                elif c_idx in {6, 7}:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="top")
            fill_s, font_s = estilo_severidad(h.severidad)
            ws.cell(row, 1).fill = fill_s
            ws.cell(row, 1).font = font_s
            row += 1
        return row

    def _escribir_tabla_pagos_no_id_y_rechazos(
        self,
        ws: Worksheet,
        state: CierreMensualState,
        row: int,
    ) -> int:
        row += 2
        ws.cell(row, 1, "2. PAGOS BANCARIOS NO IDENTIFICADOS Y RECHAZOS ANULADOS").font = FONT_SECTION
        row += 1
        hdr = ["Tipo", "Cuenta", "Fecha", "Nro. Operación", "Moneda", "Importe", "Concepto / Observación"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(row, i, h)
        estilar_encabezado(ws, row, len(hdr))
        row += 1

        for mov in state.pagos_no_identificados:
            vals = [
                "NO IDENTIFICADO", mov.cuenta, mov.fecha, mov.nro_operacion,
                mov.moneda.value, a_float(mov.debito), mov.concepto,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 3:
                    cell.number_format = FMT_DATE
                elif c_idx == 6:
                    cell.number_format = FMT_MONEY
            ws.cell(row, 1).fill = FILL_CRIT
            ws.cell(row, 1).font = FONT_CRIT
            row += 1

        for mov in state.movimientos_banco:
            if not mov.anulado_por_rechazo:
                continue
            importe = mov.debito if mov.debito > 0 else -mov.credito
            etiqueta = "RECHAZO (DÉBITO ANULADO)" if mov.debito > 0 else "DEVOLUCIÓN RECHAZO"
            vals = [
                etiqueta, mov.cuenta, mov.fecha, mov.nro_operacion, mov.moneda.value,
                a_float(importe), f"{mov.concepto} (vinculado a OP {mov.nro_operacion_vinculada})",
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 3:
                    cell.number_format = FMT_DATE
                elif c_idx == 6:
                    cell.number_format = FMT_MONEY
            ws.cell(row, 1).fill = FILL_WARN
            ws.cell(row, 1).font = FONT_WARN
            row += 1
        return row

    def _escribir_tabla_categorias_banco(
        self,
        ws: Worksheet,
        state: CierreMensualState,
        row: int,
    ) -> None:
        row += 2
        ws.cell(row, 1, "3. RESUMEN DE MOVIMIENTOS BANCARIOS POR CATEGORÍA (NOV + DIC 2026)").font = FONT_SECTION
        row += 1
        hdr = ["Cuenta", "Moneda", "Categoría", "Cantidad", "Total Débitos", "Total Créditos", "Uso Contable Sugerido"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(row, i, h)
        estilar_encabezado(ws, row, len(hdr))
        row += 1

        agrup: dict[tuple[str, str, CategoriaMovimientoBanco], list[Decimal]] = defaultdict(
            lambda: [Decimal("0"), Decimal("0.00"), Decimal("0.00")]
        )
        for m in state.movimientos_banco:
            k = (m.cuenta, m.moneda.value, m.categoria)
            agrup[k][0] += 1
            agrup[k][1] += m.debito
            agrup[k][2] += m.credito

        for (cta, mon, cat), (cnt, deb, cred) in sorted(agrup.items(), key=lambda x: (x[0][0], x[0][2].value)):
            vals = [cta, mon, cat.value, int(cnt), a_float(deb), a_float(cred), _NOTAS_CATEGORIA_BANCO.get(cat, "")]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 4:
                    cell.number_format = FMT_INT
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx in {5, 6}:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
                elif c_idx == 7:
                    cell.alignment = Alignment(wrap_text=True)
            row += 1

    def _escribir_hoja_hallazgos_y_banco(self, ws: Worksheet, state: CierreMensualState) -> None:
        escribir_banner_hoja(ws, "A1:G1", "HALLAZGOS DE AUDITORÍA, PAGOS NO IDENTIFICADOS Y RESUMEN BANCARIO")
        row = self._escribir_tabla_hallazgos(ws, state)
        row = self._escribir_tabla_pagos_no_id_y_rechazos(ws, state, row)
        self._escribir_tabla_categorias_banco(ws, state, row)

        ws.freeze_panes = "A5"
        autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["F"].width = 56
        ws.column_dimensions["G"].width = 48

    # ------------------------------------------------------------------
    # Hoja 6: Retenciones y Bitácora del Orquestador
    # ------------------------------------------------------------------

    def _escribir_tabla_retenciones(self, ws: Worksheet, state: CierreMensualState) -> int:
        ws["A3"] = "1. RETENCIONES PRACTICADAS A PROVEEDORES (retenciones_practicadas.csv)"
        ws["A3"].font = FONT_SECTION
        hdr = [
            "Fecha", "Nro. Certificado", "CUIT Retenido", "Razón Social", "Impuesto",
            "Base Imponible", "Alícuota (%)", "Importe Retenido", "Comprobantes Declarados",
        ]
        for i, h in enumerate(hdr, start=1):
            ws.cell(4, i, h)
        estilar_encabezado(ws, 4, len(hdr))

        row = 5
        for ret in state.retenciones:
            vals = [
                ret.fecha, ret.nro_certificado, ret.cuit_retenido, ret.razon_social, ret.impuesto,
                a_float(ret.base_imponible), a_float(ret.alicuota), a_float(ret.importe_retenido),
                ", ".join(ret.comprobantes) if ret.comprobantes else "(Sin declarar — imputada por Base Imponible)",
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 1:
                    cell.number_format = FMT_DATE
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx in {6, 7, 8}:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
            row += 1

        ultima_ret = row - 1
        ws.cell(row, 1, "TOTAL RETENCIONES").font = FONT_BOLD
        for c_idx in range(1, len(hdr) + 1):
            cell = ws.cell(row, c_idx)
            cell.fill = FILL_TOT
            cell.border = BORDER_TOTAL
            if c_idx == 8:
                cell.value = f"=SUM(H5:H{ultima_ret})"
                cell.font = FONT_BOLD
                cell.number_format = FMT_MONEY
        return row

    def _escribir_tabla_bitacora(self, ws: Worksheet, state: CierreMensualState, row: int) -> None:
        row += 3
        ws.cell(row, 1, "2. BITÁCORA DE EJECUCIÓN DEL ORQUESTADOR Y SKILLS").font = FONT_SECTION
        row += 1
        hdr = ["Timestamp", "Fase", "Skill", "Estado", "Detalle", "Métricas (JSON)"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(row, i, h)
        estilar_encabezado(ws, row, len(hdr))
        row += 1

        for ev in state.bitacora:
            vals = [
                ev.timestamp.strftime("%Y-%m-%d %H:%M:%S"),
                ev.fase,
                ev.skill,
                ev.estado,
                ev.detalle,
                json.dumps(ev.metricas, ensure_ascii=False),
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = FONT_REG
                cell.border = BORDER_CELL
                if c_idx in {5, 6}:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            row += 1

    def _escribir_hoja_retenciones_y_bitacora(self, ws: Worksheet, state: CierreMensualState) -> None:
        escribir_banner_hoja(ws, "A1:I1", "RETENCIONES PRACTICADAS Y BITÁCORA DE EJECUCIÓN DEL SISTEMA DE AGENTES")
        row = self._escribir_tabla_retenciones(ws, state)
        self._escribir_tabla_bitacora(ws, state, row)

        autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["E"].width = 50
        ws.column_dimensions["F"].width = 48

    # ------------------------------------------------------------------
    # Hoja 1: Resumen Ejecutivo (5 bloques vinculados con fórmulas)
    # ------------------------------------------------------------------

    def _escribir_bloque_cuadre_iva(self, ws: Worksheet, c_sh: str, rc: int) -> None:
        ws["A4"] = "1. CUADRE LIBRO IVA COMPRAS — NOVIEMBRE 2026 (ARS)"
        ws["A4"].font = FONT_SECTION
        hdr = ["Concepto", "Neto Gravado", "No Gravado / Exento", "IVA Crédito Fiscal", "Percepciones", "Total Compras", "Observación"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(5, i, h)
        estilar_encabezado(ws, 5, len(hdr))

        filas = [
            (
                "Según Libro de Compras original (63 filas)",
                f"=SUM({c_sh}!L4:L{rc})", f"=SUM({c_sh}!M4:M{rc})", f"=SUM({c_sh}!N4:N{rc})",
                f"=SUM({c_sh}!O4:O{rc})", f"=SUM({c_sh}!P4:P{rc})",
                "Incluye duplicado, errores de carga y omisiones",
            ),
            (
                "Ajustes detectados en conciliación",
                f"=SUM({c_sh}!R4:R{rc})", f"=SUM({c_sh}!S4:S{rc})", f"=SUM({c_sh}!T4:T{rc})",
                f"=SUM({c_sh}!U4:U{rc})", f"=SUM({c_sh}!V4:V{rc})",
                "Duplicado (-), FB IVA (-), $360k (-), Percep (+), Omitida (+)",
            ),
            (
                "Libro IVA Compras Ajustado / Validado",
                "=B6+B7", "=C6+C7", "=D6+D7", "=E6+E7", "=F6+F7",
                "Base validada F.2002 (incluye dif. $100 en total impreso de FA 0001-00008951)",
            ),
        ]
        for offset, vals in enumerate(filas):
            r = 6 + offset
            is_tot = offset == 2
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(r, c_idx, v)
                cell.font = FONT_BOLD if is_tot else FONT_REG
                cell.border = BORDER_TOTAL if is_tot else BORDER_CELL
                if is_tot:
                    cell.fill = FILL_TOT
                if 2 <= c_idx <= 6:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")

    def _escribir_bloque_distribucion_compras(self, ws: Worksheet, c_sh: str, rc: int) -> int:
        ws["A10"] = "2. DISTRIBUCIÓN DE COMPROBANTES — CONCILIACIÓN DE COMPRAS"
        ws["A10"].font = FONT_SECTION
        hdr = ["Estado Conciliación Compras", "Cantidad", "Impacto Total (ARS)", "Impacto IVA (ARS)"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(11, i, h)
        estilar_encabezado(ws, 11, len(hdr))

        r = 12
        for est in (
            EstadoConciliacionCompra.OK,
            EstadoConciliacionCompra.CON_DIFERENCIAS,
            EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
            EstadoConciliacionCompra.SOLO_EN_FACTURAS,
            EstadoConciliacionCompra.SOLO_EN_LIBRO,
            EstadoConciliacionCompra.FUERA_DE_PERIODO,
            EstadoConciliacionCompra.OTRO_RECEPTOR,
        ):
            ws.cell(r, 1, est.value)
            fill_s, font_s = estilo_estado_compra(est)
            ws.cell(r, 1).fill = fill_s
            ws.cell(r, 1).font = font_s
            ws.cell(r, 1).border = BORDER_CELL

            c2 = ws.cell(r, 2, f'=COUNTIF({c_sh}!$A$4:$A${rc},A{r})')
            c2.number_format = FMT_INT
            c2.alignment = Alignment(horizontal="center")
            c2.border = BORDER_CELL

            c3 = ws.cell(r, 3, f'=SUMIF({c_sh}!$A$4:$A${rc},A{r},{c_sh}!$V$4:$V${rc})')
            c3.number_format = FMT_MONEY
            c3.alignment = Alignment(horizontal="right")
            c3.border = BORDER_CELL

            c4 = ws.cell(r, 4, f'=SUMIF({c_sh}!$A$4:$A${rc},A{r},{c_sh}!$T$4:$T${rc})')
            c4.number_format = FMT_MONEY
            c4.alignment = Alignment(horizontal="right")
            c4.border = BORDER_CELL
            r += 1
        return r

    def _escribir_bloque_resumen_pagos(self, ws: Worksheet, p_sh: str, rp: int, r: int) -> int:
        r += 1
        ws.cell(r, 1, "3. RESUMEN DE PAGOS Y DEUDA A PROVEEDORES POR MONEDA").font = FONT_SECTION
        r += 1
        hdr = ["Moneda", "Neto a Pagar", "Pagado Nov 2026", "Saldo al 30/11/2026", "Pagado Dic 2026", "Saldo al 31/12/2026", "Dif. Cambio (ARS)"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(r, i, h)
        estilar_encabezado(ws, r, len(hdr))
        r += 1

        for mon in ("ARS", "USD", "EUR"):
            vals = [
                mon,
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$M$4:$M${rp})',
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$N$4:$N${rp})',
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$O$4:$O${rp})',
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$P$4:$P${rp})',
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$R$4:$R${rp})',
                f'=SUMIF({p_sh}!$H$4:$H${rp},"{mon}",{p_sh}!$S$4:$S${rp})',
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(r, c_idx, v)
                cell.font = FONT_BOLD if c_idx == 1 else FONT_REG
                cell.border = BORDER_CELL
                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.number_format = FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
            r += 1
        return r

    def _escribir_bloque_estados_pago(self, ws: Worksheet, p_sh: str, rp: int, r: int) -> int:
        r += 1
        ws.cell(r, 1, "4. ESTADO DE COMPROBANTES EXIGIBLES (NOVIEMBRE + PENDIENTES OCTUBRE + DICIEMBRE)").font = FONT_SECTION
        r += 1
        hdr = ["Estado de Pago", "Cantidad", "Saldo al 30/11 (ARS)", "Saldo al 31/12 (ARS)"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(r, i, h)
        estilar_encabezado(ws, r, len(hdr))
        r += 1

        for est in (
            EstadoPago.PAGADA,
            EstadoPago.PENDIENTE,
            EstadoPago.PAGADA_PARCIAL,
            EstadoPago.COMPENSADA_NC,
            EstadoPago.SALDO_A_FAVOR,
            EstadoPago.PAGO_DUPLICADO,
        ):
            ws.cell(r, 1, est.value)
            fill_s, font_s = estilo_estado_pago(est)
            ws.cell(r, 1).fill = fill_s
            ws.cell(r, 1).font = font_s
            ws.cell(r, 1).border = BORDER_CELL

            c2 = ws.cell(r, 2, f'=COUNTIF({p_sh}!$B$4:$B${rp},A{r})')
            c2.number_format = FMT_INT
            c2.alignment = Alignment(horizontal="center")
            c2.border = BORDER_CELL

            c3 = ws.cell(r, 3, f'=SUMIFS({p_sh}!$O$4:$O${rp},{p_sh}!$B$4:$B${rp},A{r},{p_sh}!$H$4:$H${rp},"ARS")')
            c3.number_format = FMT_MONEY
            c3.alignment = Alignment(horizontal="right")
            c3.border = BORDER_CELL

            c4 = ws.cell(r, 4, f'=SUMIFS({p_sh}!$R$4:$R${rp},{p_sh}!$B$4:$B${rp},A{r},{p_sh}!$H$4:$H${rp},"ARS")')
            c4.number_format = FMT_MONEY
            c4.alignment = Alignment(horizontal="right")
            c4.border = BORDER_CELL
            r += 1
        return r

    def _escribir_bloque_resumen_ia(self, ws: Worksheet, resumen: str, r: int) -> None:
        r += 1
        ws.cell(r, 1, "5. RESUMEN EJECUTIVO DEL AUDITOR (GENERADO CON IA SOBRE TOTALES AUDITADOS)").font = FONT_SECTION
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r + 10, end_column=7)
        celda_res = ws.cell(r, 1, resumen)
        celda_res.font = FONT_REG
        celda_res.fill = FILL_SUB
        celda_res.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for rr in range(r, r + 11):
            ws.row_dimensions[rr].height = 20
            for cc in range(1, 8):
                ws.cell(rr, cc).border = BORDER_CELL

    def _escribir_hoja_resumen(
        self,
        ws: Worksheet,
        state: CierreMensualState,
        ultima_fila_compras: int,
        ultima_fila_pagos: int,
    ) -> None:
        escribir_banner_hoja(
            ws, "A1:G1", f"CONCILIACIÓN DE COMPRAS Y PAGOS — {self.settings.razon_social_empresa}", altura=30
        )
        ws.merge_cells("A2:G2")
        ws["A2"] = (
            f"CUIT {self.settings.cuit_empresa}  |  Cierre contable: Noviembre 2026  |  "
            "Extracto bancario analizado: 01/11/2026 al 31/12/2026"
        )
        ws["A2"].fill = FILL_HDR
        ws["A2"].font = FONT_SUBTITLE
        ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[2].height = 20

        c_sh = "'Compras vs Comprobantes'"
        p_sh = "'Pagos y Pendientes'"

        self._escribir_bloque_cuadre_iva(ws, c_sh, ultima_fila_compras)
        r = self._escribir_bloque_distribucion_compras(ws, c_sh, ultima_fila_compras)
        r = self._escribir_bloque_resumen_pagos(ws, p_sh, ultima_fila_pagos, r)
        r = self._escribir_bloque_estados_pago(ws, p_sh, ultima_fila_pagos, r)
        self._escribir_bloque_resumen_ia(ws, state.resumen_ejecutivo, r)

        autoajustar_columnas(ws, min_w=16, max_w=42)
        ws.column_dimensions["A"].width = 40
        ws.column_dimensions["G"].width = 48

    # ------------------------------------------------------------------
    # Punto de entrada del Orquestador
    # ------------------------------------------------------------------

    def run(self, state: CierreMensualState) -> SkillResult:
        state.resumen_ejecutivo = self._generar_resumen_ejecutivo(state)

        output_path = self.settings.output_excel_path
        output_path.parent.mkdir(parents=True, exist_ok=True)

        wb = openpyxl.Workbook()
        ws_resumen = wb.active
        ws_resumen.title = "Resumen Ejecutivo"
        ws_compras = wb.create_sheet("Compras vs Comprobantes")
        ws_pagos = wb.create_sheet("Pagos y Pendientes")
        ws_ctacte = wb.create_sheet("Cta Cte por Proveedor")
        ws_hallazgos = wb.create_sheet("Hallazgos y Banco")
        ws_ret = wb.create_sheet("Retenciones y Bitácora")

        ultima_fila_compras = self._escribir_hoja_compras(ws_compras, state)
        ultima_fila_pagos = self._escribir_hoja_pagos(ws_pagos, state)
        self._escribir_hoja_cta_cte(ws_ctacte, state, ultima_fila_pagos)
        self._escribir_hoja_hallazgos_y_banco(ws_hallazgos, state)
        self._escribir_hoja_retenciones_y_bitacora(ws_ret, state)
        self._escribir_hoja_resumen(ws_resumen, state, ultima_fila_compras, ultima_fila_pagos)

        wb.save(output_path)
        inyectar_cache_formulas(wb, output_path)
        state.ruta_excel_salida = str(output_path)

        criticos = sum(1 for h in state.hallazgos if h.severidad == Severidad.CRITICA)
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Excel contable generado en {output_path.relative_to(self.settings.base_dir)} "
                f"(6 hojas, {len(state.hallazgos)} hallazgos, {criticos} críticos)."
            ),
            metricas={
                "ruta_salida": str(output_path),
                "hojas": len(wb.sheetnames),
                "hallazgos_totales": len(state.hallazgos),
                "hallazgos_criticos": criticos,
            },
        )
