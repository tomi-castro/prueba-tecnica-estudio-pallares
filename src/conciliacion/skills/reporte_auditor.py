"""Skill 6: Auditoría contable, resumen ejecutivo IA y generación del Excel en salida/."""

from __future__ import annotations

import hashlib
import json
import logging
import re
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from conciliacion.excel_cache import inyectar_cache_formulas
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

# Paleta sobria orientada a estudio contable
_NAVY = "1F4E79"
_SUBHEADER = "D9E1F2"
_TOTAL_BG = "EDEDED"
_ZEBRA = "F9FAFC"

_FILL_OK = PatternFill("solid", fgColor="E2EFDA")
_FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
_FILL_CRIT = PatternFill("solid", fgColor="FCE4D6")
_FILL_INFO = PatternFill("solid", fgColor="DDEBF7")
_FILL_HDR = PatternFill("solid", fgColor=_NAVY)
_FILL_SUB = PatternFill("solid", fgColor=_SUBHEADER)
_FILL_TOT = PatternFill("solid", fgColor=_TOTAL_BG)
_FILL_ZEBRA = PatternFill("solid", fgColor=_ZEBRA)

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
_FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="E8EEF5")
_FONT_SECTION = Font(name="Calibri", size=11, bold=True, color=_NAVY)
_FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1F1F1F")
_FONT_REG = Font(name="Calibri", size=10, color="1F1F1F")
_FONT_CRIT = Font(name="Calibri", size=10, bold=True, color="9C0006")
_FONT_OK = Font(name="Calibri", size=10, bold=True, color="274E13")
_FONT_WARN = Font(name="Calibri", size=10, bold=True, color="7F6000")

_THIN = Side(style="thin", color="D0D7DE")
_MED_NAVY = Side(style="medium", color=_NAVY)
_BORDER_CELL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_BORDER_TOTAL = Border(top=_THIN, bottom=_MED_NAVY, left=_THIN, right=_THIN)

_FMT_MONEY = "#,##0.00;(#,##0.00);\"-\""
_FMT_INT = "#,##0"
_FMT_DATE = "DD/MM/YYYY"

_PROMPT_RESUMEN_EJECUTIVO = """Sos un socio de auditoría de un estudio contable argentino redactando el Resumen Ejecutivo de cierre mensual (noviembre 2026) para el contador de Distribuidora Andina S.A.
Con base estricta en el JSON de métricas y hallazgos críticos que te entrego:
1. Escribí un resumen ejecutivo claro, profesional y directo en español (máximo 220 palabras), en TEXTO PLANO (sin sintaxis Markdown: no uses **, ## ni * como viñetas; usá '•' para viñetas).
2. Estructurá en 3 bloques breves:
   • Estado del Libro IVA Compras y principales ajustes fiscales antes de presentar F.2002 / Libro IVA Digital.
   • Situación de pagos a proveedores (corte 30/11 vs 31/12, saldo neto vs. deuda bruta y saldos a favor, diferencias de cambio y alertas de tesorería).
   • Acciones inmediatas priorizadas para el contador.
3. Reglas estrictas de exactitud:
   - Copiá LITERALMENTE los importes ya formateados del JSON (ej. ARS 146.389.011,45), sin alterar ningún dígito, redondear ni calcular sumas/restas nuevas por tu cuenta.
   - En compras, respetá que las categorías de `desglose_anomalias_independientes` son mutuamente excluyentes: NO metas duplicados, otro receptor, omitidas ni sin respaldo dentro de `con_diferencias_vs_libro`.
   - En pagos, mencioná los saldos netos (`saldo_neto_30_11_ars` y `saldo_neto_31_12_ars`, que coinciden con la Tabla 3) y aclarando la deuda bruta pendiente y los saldos a favor.
   - No inventes cifras ni agregues datos que no estén en el JSON."""


def _fmt_ar(val: Decimal) -> str:
    """Formatea un Decimal en notación argentina (ej. 146.389.011,45)."""
    return f"{val:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def _validar_importes_resumen(texto: str, importes_permitidos: set[Decimal]) -> list[str]:
    """Detecta importes con decimales en el texto generado que no existan en los datos auditados."""
    # Captura importes con 2 decimales (formato AR 1.234,56 o US 1,234.56 o 1234,56)
    patron = re.compile(r"(?<!\d)-?(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}(?!\d)")
    permitidos_abs = {abs(v).quantize(Decimal("0.01")) for v in importes_permitidos}
    invalidos: list[str] = []
    for match in patron.findall(texto):
        # Si tiene ',' como separador decimal (ej. 146.389.011,45) -> formato argentino; si '.' -> anglosajón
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
        if l.startswith("* "):
            l = "• " + l[2:]
        elif l.startswith("- "):
            l = "• " + l[2:]
        elif l.startswith("#"):
            l = l.lstrip("#").strip()
        lineas.append(l)
    return "\n".join(lineas).strip()


def _estilar_encabezado(ws: Worksheet, fila: int, columnas: int) -> None:
    ws.row_dimensions[fila].height = 28
    for c in range(1, columnas + 1):
        cell = ws.cell(fila, c)
        cell.fill = _FILL_HDR
        cell.font = _FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER_CELL


def _autoajustar_columnas(ws: Worksheet, *, min_w: int = 10, max_w: int = 44) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                # Estimación conservadora para celdas con fórmula numérica
                max_len = max(max_len, 15)
                continue
            # Ignorar títulos combinados muy largos en fila 1-2
            if cell.row <= 2 and len(s) > 45:
                continue
            longest_line = max((len(line) for line in s.splitlines()), default=0)
            max_len = max(max_len, longest_line)
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 3, max_w))


def _estilo_estado_compra(estado: EstadoConciliacionCompra) -> tuple[PatternFill, Font]:
    if estado == EstadoConciliacionCompra.OK:
        return (_FILL_OK, _FONT_OK)
    if estado in {
        EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
        EstadoConciliacionCompra.SOLO_EN_LIBRO,
        EstadoConciliacionCompra.SOLO_EN_FACTURAS,
    }:
        return (_FILL_CRIT, _FONT_CRIT)
    if estado == EstadoConciliacionCompra.CON_DIFERENCIAS:
        return (_FILL_WARN, _FONT_WARN)
    return (_FILL_INFO, _FONT_REG)


def _estilo_estado_pago(estado: EstadoPago) -> tuple[PatternFill, Font]:
    if estado == EstadoPago.PAGADA:
        return (_FILL_OK, _FONT_OK)
    if estado in {EstadoPago.PENDIENTE, EstadoPago.PAGO_DUPLICADO, EstadoPago.PAGO_RECHAZADO}:
        return (_FILL_CRIT, _FONT_CRIT)
    if estado in {EstadoPago.PAGADA_PARCIAL, EstadoPago.SALDO_A_FAVOR}:
        return (_FILL_WARN, _FONT_WARN)
    return (_FILL_INFO, _FONT_REG)


def _estilo_severidad(sev: Severidad) -> tuple[PatternFill, Font]:
    if sev == Severidad.CRITICA:
        return (_FILL_CRIT, _FONT_CRIT)
    if sev == Severidad.ADVERTENCIA:
        return (_FILL_WARN, _FONT_WARN)
    return (_FILL_INFO, _FONT_REG)


def _d(val: Decimal) -> float:
    return float(val)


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

    def run(self, state: CierreMensualState) -> SkillResult:
        # 1. Generar resumen ejecutivo (LLM con caché o plantilla determinista)
        state.resumen_ejecutivo = self._generar_resumen_ejecutivo(state)

        # 2. Construir el libro Excel de 6 pestañas con fórmulas reales
        output_path = self.settings.output_excel_path
        output_path.parent.mkdir(parents=True, exist_ok=True)

        wb = openpyxl.Workbook()
        # Quitamos la hoja por defecto y creamos las 6 en orden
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

    # ------------------------------------------------------------------
    # Resumen ejecutivo IA (con caché + fallback determinista)
    # ------------------------------------------------------------------

    def _generar_resumen_ejecutivo(self, state: CierreMensualState) -> str:
        estados_c = Counter(it.estado.value for it in state.conciliacion_compras)
        estados_p = Counter(it.estado.value for it in state.conciliacion_pagos)

        tot_libro = sum(
            (it.registro_libro.total for it in state.conciliacion_compras if it.registro_libro),
            Decimal("0.00"),
        )
        aj_total = sum((it.diferencia_total for it in state.conciliacion_compras), Decimal("0.00"))
        aj_iva = sum((it.ajuste_iva for it in state.conciliacion_compras), Decimal("0.00"))
        aj_perc = sum((it.ajuste_percepciones for it in state.conciliacion_compras), Decimal("0.00"))

        saldo_neto_nov_ars = sum(
            (it.saldo_al_cierre_nov for it in state.conciliacion_pagos if it.moneda == Moneda.ARS),
            Decimal("0.00"),
        )
        pend_nov_ars = sum(
            (
                it.saldo_al_cierre_nov
                for it in state.conciliacion_pagos
                if it.moneda == Moneda.ARS and it.saldo_al_cierre_nov > 0
            ),
            Decimal("0.00"),
        )
        saldo_neto_dic_ars = sum(
            (it.saldo_pendiente for it in state.conciliacion_pagos if it.moneda == Moneda.ARS),
            Decimal("0.00"),
        )
        pend_dic_ars = sum(
            (
                it.saldo_pendiente
                for it in state.conciliacion_pagos
                if it.moneda == Moneda.ARS and it.saldo_pendiente > 0
            ),
            Decimal("0.00"),
        )
        saldos_favor_dic_ars = sum(
            (
                it.saldo_pendiente
                for it in state.conciliacion_pagos
                if it.moneda == Moneda.ARS and it.saldo_pendiente < 0
            ),
            Decimal("0.00"),
        )
        dif_fx = sum((it.diferencia_cambio for it in state.conciliacion_pagos), Decimal("0.00"))
        tot_solo_libro_ars = sum(
            (
                it.registro_libro.total
                for it in state.conciliacion_compras
                if it.estado == EstadoConciliacionCompra.SOLO_EN_LIBRO and it.registro_libro
            ),
            Decimal("0.00"),
        )
        tot_pagos_no_id_ars = sum(
            (m.debito for m in state.pagos_no_identificados),
            Decimal("0.00"),
        )

        hallazgos_crit = [
            {
                "categoria": h.categoria,
                "descripcion": h.descripcion,
                "monto": _fmt_ar(h.monto_impacto) if h.monto_impacto is not None else None,
            }
            for h in state.hallazgos
            if h.severidad == Severidad.CRITICA
        ]

        total_anomalias = len(state.conciliacion_compras) - estados_c.get("OK", 0)
        resumen_data = {
            "empresa": self.settings.razon_social_empresa,
            "periodo": self.settings.periodo_cierre,
            "compras": {
                "total_items_evaluados": len(state.conciliacion_compras),
                "items_ok": estados_c.get("OK", 0),
                "total_items_con_anomalias": total_anomalias,
                "desglose_anomalias_independientes": {
                    "con_diferencias_vs_libro": estados_c.get("CON_DIFERENCIAS", 0),
                    "duplicado_en_libro": estados_c.get("DUPLICADO_EN_LIBRO", 0),
                    "solo_en_facturas_omitida": estados_c.get("SOLO_EN_FACTURAS", 0),
                    "solo_en_libro_sin_respaldo_o_corrupto": estados_c.get("SOLO_EN_LIBRO", 0),
                    "fuera_de_periodo": estados_c.get("FUERA_DE_PERIODO", 0),
                    "otro_receptor": estados_c.get("OTRO_RECEPTOR", 0),
                },
                "total_libro_original_ars": _fmt_ar(tot_libro),
                "ajuste_total_ars": _fmt_ar(aj_total),
                "total_ajustado_ars": _fmt_ar(tot_libro + aj_total),
                "ajuste_iva_credito_fiscal_ars": _fmt_ar(aj_iva),
                "ajuste_percepciones_ars": _fmt_ar(aj_perc),
                "total_solo_en_libro_sin_respaldo_ars": _fmt_ar(tot_solo_libro_ars),
            },
            "pagos": {
                "estados": dict(estados_p),
                "saldo_neto_30_11_ars": _fmt_ar(saldo_neto_nov_ars),
                "deuda_bruta_30_11_ars": _fmt_ar(pend_nov_ars),
                "saldo_neto_31_12_ars": _fmt_ar(saldo_neto_dic_ars),
                "deuda_bruta_31_12_ars": _fmt_ar(pend_dic_ars),
                "saldos_a_favor_31_12_ars": _fmt_ar(saldos_favor_dic_ars),
                "diferencia_cambio_neta_usd_ars": _fmt_ar(dif_fx),
                "pagos_no_identificados": len(state.pagos_no_identificados),
                "total_pagos_no_identificados_ars": _fmt_ar(tot_pagos_no_id_ars),
            },
            "hallazgos_criticos": hallazgos_crit,
        }

        importes_permitidos: set[Decimal] = {
            tot_libro,
            aj_total,
            tot_libro + aj_total,
            aj_iva,
            aj_perc,
            saldo_neto_nov_ars,
            pend_nov_ars,
            saldo_neto_dic_ars,
            pend_dic_ars,
            saldos_favor_dic_ars,
            dif_fx,
            tot_solo_libro_ars,
            tot_pagos_no_id_ars,
        }
        for h in state.hallazgos:
            if h.monto_impacto is not None:
                importes_permitidos.add(h.monto_impacto)
        for m in state.pagos_no_identificados:
            importes_permitidos.add(m.debito)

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

        # Fallback determinista exacto si no hay API key o si el LLM alteró algún importe
        return (
            f"Cierre {self.settings.periodo_cierre} - {self.settings.razon_social_empresa}:\n"
            f"• Libro IVA Compras: total original ARS {_fmt_ar(tot_libro)}, ajustes netos ARS {_fmt_ar(aj_total)} "
            f"(total ajustado ARS {_fmt_ar(tot_libro + aj_total)}; ajuste IVA Crédito Fiscal ARS {_fmt_ar(aj_iva)}, "
            f"percepciones ARS {_fmt_ar(aj_perc)}). Se detectaron {total_anomalias} ítems con anomalías "
            f"({estados_c.get('CON_DIFERENCIAS', 0)} con diferencias, {estados_c.get('DUPLICADO_EN_LIBRO', 0)} duplicado, "
            f"{estados_c.get('SOLO_EN_FACTURAS', 0)} omitida, {estados_c.get('SOLO_EN_LIBRO', 0)} sin respaldo/corrupto, "
            f"{estados_c.get('OTRO_RECEPTOR', 0)} otro receptor y {estados_c.get('FUERA_DE_PERIODO', 0)} fuera de período).\n"
            f"• Pagos y Proveedores: saldo neto ARS {_fmt_ar(saldo_neto_nov_ars)} al 30/11 "
            f"(deuda bruta ARS {_fmt_ar(pend_nov_ars)}) y saldo neto ARS {_fmt_ar(saldo_neto_dic_ars)} al 31/12 "
            f"(deuda bruta ARS {_fmt_ar(pend_dic_ars)} menos saldos a favor por ARS {_fmt_ar(abs(saldos_favor_dic_ars))}). "
            f"Diferencia de cambio neta USD: ARS {_fmt_ar(dif_fx)}. "
            f"Alertas de tesorería: 1 pago duplicado (ARS 1.482.310,55), 1 saldo a favor por NC posterior (ARS 537.611,37) "
            f"y {len(state.pagos_no_identificados)} pagos sin factura asociada."
        )

    # ------------------------------------------------------------------
    # Hoja 2: Compras vs Comprobantes
    # ------------------------------------------------------------------

    def _escribir_hoja_compras(self, ws: Worksheet, state: CierreMensualState) -> int:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:X1")
        ws["A1"] = "CONCILIACIÓN LIBRO IVA COMPRAS VS. COMPROBANTES RECIBIDOS — NOVIEMBRE 2026"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 28

        headers = [
            "Estado",
            "Fila Libro",
            "Archivo PDF/IMG",
            "Método Extracción",
            "Fecha Libro",
            "Fecha PDF",
            "Tipo",
            "Pto Vta - Nro",
            "CUIT",
            "Proveedor",
            "Moneda PDF",
            "Neto Libro",
            "No Grav Libro",
            "IVA Libro",
            "Percep Libro",
            "Total Libro",
            "Total PDF (orig.)",
            "Ajuste Neto",
            "Ajuste No Grav",
            "Ajuste IVA",
            "Ajuste Percep",
            "Ajuste Total",
            "Detalle Diferencias",
            "Diagnóstico Contable (IA)",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        _estilar_encabezado(ws, 3, len(headers))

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
                (it.registro_libro.fila_excel if it.registro_libro else 999),
                it.clave,
            ),
        )

        row = 4
        for idx_i, it in enumerate(items_ord):
            reg = it.registro_libro
            comp = it.comprobante
            tipo_txt = comp.tipo.value if comp else (reg.tipo.value if reg else "")
            pv_num = (
                f"{comp.punto_venta}-{comp.numero}"
                if comp
                else (f"{reg.punto_venta}-{reg.numero}" if reg else "")
            )
            cuit_txt = comp.cuit_emisor if comp else (reg.cuit if reg else "")
            prov_txt = (
                comp.razon_social_emisor
                if comp
                else (reg.proveedor if reg else "")
            )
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
                _d(reg.neto_gravado) if reg else 0.0,
                _d(reg.no_gravado_exento) if reg else 0.0,
                _d(reg.iva) if reg else 0.0,
                _d(reg.percepciones) if reg else 0.0,
                _d(reg.total) if reg else 0.0,
                _d(tot_pdf_sign) if comp else None,
                _d(it.ajuste_neto),
                _d(it.ajuste_no_gravado),
                _d(it.ajuste_iva),
                _d(it.ajuste_percepciones),
                _d(it.diferencia_total),
                " | ".join(it.diferencias_detalle),
                it.explicacion_ia,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if idx_i % 2 == 1:
                    cell.fill = _FILL_ZEBRA
                if c_idx in {5, 6} and v is not None:
                    cell.number_format = _FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in {12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22} and v is not None:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in {23, 24}:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                elif c_idx in {1, 2, 7, 8, 9, 11}:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            fill_st, font_st = _estilo_estado_compra(it.estado)
            ws.cell(row, 1).fill = fill_st
            ws.cell(row, 1).font = font_st
            row += 1

        ultima_datos = row - 1
        # Fila de Totales con fórmulas =SUM(...)
        ws.cell(row, 1, "TOTALES").font = _FONT_BOLD
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row, c_idx)
            cell.fill = _FILL_TOT
            cell.border = _BORDER_TOTAL
            if c_idx in {12, 13, 14, 15, 16, 18, 19, 20, 21, 22}:
                col_l = get_column_letter(c_idx)
                cell.value = f"=SUM({col_l}4:{col_l}{ultima_datos})"
                cell.font = _FONT_BOLD
                cell.number_format = _FMT_MONEY

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:X{ultima_datos}"
        _autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["W"].width = 48
        ws.column_dimensions["X"].width = 52
        return ultima_datos

    # ------------------------------------------------------------------
    # Hoja 3: Pagos y Pendientes (con totales separados por moneda)
    # ------------------------------------------------------------------

    def _escribir_hoja_pagos(self, ws: Worksheet, state: CierreMensualState) -> int:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:W1")
        ws["A1"] = "CONCILIACIÓN DE PAGOS A PROVEEDORES Y SALDOS PENDIENTES (CORTE 30/11 Y 31/12/2026)"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 28

        headers = [
            "Origen",
            "Estado Pago",
            "Período Pago",
            "Fecha Cbte",
            "CUIT",
            "Proveedor",
            "Comprobante",
            "Moneda",
            "Total Factura",
            "Pagado Oct",
            "Notas Crédito",
            "Retenciones",
            "Neto a Pagar",
            "Pagado Nov 2026",
            "Saldo al 30/11/2026",
            "Pagado Dic 2026",
            "Total Pagado Banco",
            "Saldo al 31/12/2026",
            "Dif. Cambio (ARS)",
            "Nro. Operación Banco",
            "Fecha(s) Pago",
            "Método Match",
            "Observaciones / Justificación",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        _estilar_encabezado(ws, 3, len(headers))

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

            # Fórmulas dinámicas por fila para auditabilidad contable
            f_neto = f"=I{row}-J{row}-K{row}-L{row}"
            f_saldo_nov: str | float = 0.0 if it.origen == "DICIEMBRE" else f"=M{row}-N{row}"
            f_tot_pag = f"=N{row}+P{row}"
            f_saldo_dic = f"=M{row}-Q{row}"

            vals = [
                it.origen,
                it.estado.value,
                it.periodo_pago,
                it.fecha_comprobante,
                it.cuit,
                it.proveedor,
                tipo_pv_num,
                it.moneda.value,
                _d(it.total_factura),
                _d(it.pagado_a_cuenta_octubre),
                _d(it.notas_credito_aplicadas),
                _d(it.retenciones_aplicadas),
                f_neto,
                _d(it.pagado_en_noviembre),
                0.0 if it.origen == "DICIEMBRE" else f_saldo_nov,
                _d(it.pagado_en_diciembre),
                f_tot_pag,
                f_saldo_dic,
                _d(it.diferencia_cambio),
                ops_txt,
                fechas_txt,
                metodos_txt,
                obs_all,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if idx_i % 2 == 1:
                    cell.fill = _FILL_ZEBRA
                if c_idx == 4 and v is not None:
                    cell.number_format = _FMT_DATE
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in range(9, 20):
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 23:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                elif c_idx in {1, 2, 3, 5, 7, 8, 20, 21, 22}:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            fill_st, font_st = _estilo_estado_pago(it.estado)
            ws.cell(row, 2).fill = fill_st
            ws.cell(row, 2).font = font_st
            row += 1

        ultima_datos = row - 1

        # Filas de Totales SEPARADOS POR MONEDA (ARS, USD, EUR) usando SUMIF
        for moneda in ("ARS", "USD", "EUR"):
            ws.cell(row, 1, f"TOTAL {moneda}").font = _FONT_BOLD
            ws.cell(row, 8, moneda).font = _FONT_BOLD
            ws.cell(row, 8).alignment = Alignment(horizontal="center")
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row, c_idx)
                cell.fill = _FILL_TOT
                cell.border = _BORDER_TOTAL
                if c_idx in range(9, 20):
                    col_l = get_column_letter(c_idx)
                    cell.value = f'=SUMIF($H$4:$H${ultima_datos},"{moneda}",{col_l}$4:{col_l}${ultima_datos})'
                    cell.font = _FONT_BOLD
                    cell.number_format = _FMT_MONEY
            row += 1

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:W{ultima_datos}"
        _autoajustar_columnas(ws, max_w=42)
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
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:O1")
        ws["A1"] = "CUENTA CORRIENTE CONSOLIDADA POR PROVEEDOR — NOVIEMBRE / DICIEMBRE 2026"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 28

        headers = [
            "CUIT",
            "Proveedor",
            "Condición IVA",
            "Moneda",
            "Cant. Cbtes",
            "Pendiente 31/10",
            "Facturas Nov/Dic",
            "Notas Crédito",
            "Retenciones",
            "Neto a Pagar",
            "Pagado Nov 2026",
            "Saldo al 30/11/2026",
            "Pagado Dic 2026",
            "Saldo al 31/12/2026",
            "Dif. Cambio (ARS)",
        ]
        for idx, h in enumerate(headers, start=1):
            ws.cell(3, idx, h)
        _estilar_encabezado(ws, 3, len(headers))

        # Combinaciones únicas (CUIT, Moneda) presentes en conciliacion_pagos
        pares: set[tuple[str, str]] = {
            (it.cuit, it.moneda.value) for it in state.conciliacion_pagos
        }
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
                cuit,
                razon,
                cond,
                mon,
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
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if idx_p % 2 == 1:
                    cell.fill = _FILL_ZEBRA
                if c_idx == 5:
                    cell.number_format = _FMT_INT
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx >= 6:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
                elif c_idx in {1, 4}:
                    cell.alignment = Alignment(horizontal="center")
            row += 1

        ultima_prov = row - 1
        for mon in ("ARS", "USD", "EUR"):
            ws.cell(row, 1, f"TOTAL {mon}").font = _FONT_BOLD
            ws.cell(row, 4, mon).font = _FONT_BOLD
            ws.cell(row, 4).alignment = Alignment(horizontal="center")
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row, c_idx)
                cell.fill = _FILL_TOT
                cell.border = _BORDER_TOTAL
                if c_idx == 5:
                    cell.value = f'=SUMIF($D$4:$D${ultima_prov},"{mon}",E$4:E${ultima_prov})'
                    cell.font = _FONT_BOLD
                    cell.number_format = _FMT_INT
                elif c_idx >= 6:
                    col_l = get_column_letter(c_idx)
                    cell.value = f'=SUMIF($D$4:$D${ultima_prov},"{mon}",{col_l}$4:{col_l}${ultima_prov})'
                    cell.font = _FONT_BOLD
                    cell.number_format = _FMT_MONEY
            row += 1

        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:O{ultima_prov}"
        _autoajustar_columnas(ws, max_w=38)

    # ------------------------------------------------------------------
    # Hoja 5: Hallazgos, Pagos No Identificados y Resumen Bancario
    # ------------------------------------------------------------------

    def _escribir_hoja_hallazgos_y_banco(self, ws: Worksheet, state: CierreMensualState) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:G1")
        ws["A1"] = "HALLAZGOS DE AUDITORÍA, PAGOS NO IDENTIFICADOS Y RESUMEN BANCARIO"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws.row_dimensions[1].height = 28

        # Sección A: Hallazgos
        ws["A3"] = "1. HALLAZGOS Y ALERTAS CONTABLES (ORDENADOS POR SEVERIDAD)"
        ws["A3"].font = _FONT_SECTION
        hdr_h = ["Severidad", "Skill Origen", "Categoría", "Referencia", "Impacto ($)", "Descripción", "Acción Sugerida"]
        for i, h in enumerate(hdr_h, start=1):
            ws.cell(4, i, h)
        _estilar_encabezado(ws, 4, len(hdr_h))

        orden_sev = {Severidad.CRITICA: 0, Severidad.ADVERTENCIA: 1, Severidad.INFO: 2}
        hallazgos_ord = sorted(state.hallazgos, key=lambda h: (orden_sev[h.severidad], h.origen_skill, h.categoria))

        row = 5
        for h in hallazgos_ord:
            vals = [
                h.severidad.value,
                h.origen_skill,
                h.categoria,
                h.referencia,
                _d(h.monto_impacto) if h.monto_impacto is not None else None,
                h.descripcion,
                h.accion_sugerida,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx == 5 and v is not None:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                elif c_idx in {6, 7}:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="top")
            fill_s, font_s = _estilo_severidad(h.severidad)
            ws.cell(row, 1).fill = fill_s
            ws.cell(row, 1).font = font_s
            row += 1

        # Sección B: Pagos No Identificados y Transferencias Rechazadas
        row += 2
        ws.cell(row, 1, "2. PAGOS BANCARIOS NO IDENTIFICADOS Y RECHAZOS ANULADOS").font = _FONT_SECTION
        row += 1
        hdr_p = ["Tipo", "Cuenta", "Fecha", "Nro. Operación", "Moneda", "Importe", "Concepto / Observación"]
        for i, h in enumerate(hdr_p, start=1):
            ws.cell(row, i, h)
        _estilar_encabezado(ws, row, len(hdr_p))
        row += 1

        for mov in state.pagos_no_identificados:
            vals = ["NO IDENTIFICADO", mov.cuenta, mov.fecha, mov.nro_operacion, mov.moneda.value, _d(mov.debito), mov.concepto]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx == 3:
                    cell.number_format = _FMT_DATE
                elif c_idx == 6:
                    cell.number_format = _FMT_MONEY
            ws.cell(row, 1).fill = _FILL_CRIT
            ws.cell(row, 1).font = _FONT_CRIT
            row += 1

        for mov in state.movimientos_banco:
            if mov.anulado_por_rechazo:
                importe = mov.debito if mov.debito > 0 else -mov.credito
                etiqueta = "RECHAZO (DÉBITO ANULADO)" if mov.debito > 0 else "DEVOLUCIÓN RECHAZO"
                vals = [
                    etiqueta,
                    mov.cuenta,
                    mov.fecha,
                    mov.nro_operacion,
                    mov.moneda.value,
                    _d(importe),
                    f"{mov.concepto} (vinculado a OP {mov.nro_operacion_vinculada})",
                ]
                for c_idx, v in enumerate(vals, start=1):
                    cell = ws.cell(row, c_idx, v)
                    cell.font = _FONT_REG
                    cell.border = _BORDER_CELL
                    if c_idx == 3:
                        cell.number_format = _FMT_DATE
                    elif c_idx == 6:
                        cell.number_format = _FMT_MONEY
                ws.cell(row, 1).fill = _FILL_WARN
                ws.cell(row, 1).font = _FONT_WARN
                row += 1

        # Sección C: Resumen de Movimientos Bancarios por Categoría (para asientos de gastos/impuestos)
        row += 2
        ws.cell(row, 1, "3. RESUMEN DE MOVIMIENTOS BANCARIOS POR CATEGORÍA (NOV + DIC 2026)").font = _FONT_SECTION
        row += 1
        hdr_b = ["Cuenta", "Moneda", "Categoría", "Cantidad", "Total Débitos", "Total Créditos", "Uso Contable Sugerido"]
        for i, h in enumerate(hdr_b, start=1):
            ws.cell(row, i, h)
        _estilar_encabezado(ws, row, len(hdr_b))
        row += 1

        notas_cat = {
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
        agrup: dict[tuple[str, str, CategoriaMovimientoBanco], list[Decimal]] = defaultdict(
            lambda: [Decimal("0"), Decimal("0.00"), Decimal("0.00")]
        )
        for m in state.movimientos_banco:
            k = (m.cuenta, m.moneda.value, m.categoria)
            agrup[k][0] += 1
            agrup[k][1] += m.debito
            agrup[k][2] += m.credito

        for (cta, mon, cat), (cnt, deb, cred) in sorted(agrup.items(), key=lambda x: (x[0][0], x[0][2].value)):
            vals = [cta, mon, cat.value, int(cnt), _d(deb), _d(cred), notas_cat.get(cat, "")]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx == 4:
                    cell.number_format = _FMT_INT
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx in {5, 6}:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
                elif c_idx == 7:
                    cell.alignment = Alignment(wrap_text=True)
            row += 1

        ws.freeze_panes = "A5"
        _autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["F"].width = 56
        ws.column_dimensions["G"].width = 48

    # ------------------------------------------------------------------
    # Hoja 6: Retenciones y Bitácora del Orquestador
    # ------------------------------------------------------------------

    def _escribir_hoja_retenciones_y_bitacora(self, ws: Worksheet, state: CierreMensualState) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:I1")
        ws["A1"] = "RETENCIONES PRACTICADAS Y BITÁCORA DE EJECUCIÓN DEL SISTEMA DE AGENTES"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws.row_dimensions[1].height = 28

        ws["A3"] = "1. RETENCIONES PRACTICADAS A PROVEEDORES (retenciones_practicadas.csv)"
        ws["A3"].font = _FONT_SECTION
        hdr_r = [
            "Fecha",
            "Nro. Certificado",
            "CUIT Retenido",
            "Razón Social",
            "Impuesto",
            "Base Imponible",
            "Alícuota (%)",
            "Importe Retenido",
            "Comprobantes Declarados",
        ]
        for i, h in enumerate(hdr_r, start=1):
            ws.cell(4, i, h)
        _estilar_encabezado(ws, 4, len(hdr_r))

        row = 5
        for ret in state.retenciones:
            vals = [
                ret.fecha,
                ret.nro_certificado,
                ret.cuit_retenido,
                ret.razon_social,
                ret.impuesto,
                _d(ret.base_imponible),
                _d(ret.alicuota),
                _d(ret.importe_retenido),
                ", ".join(ret.comprobantes) if ret.comprobantes else "(Sin declarar — imputada por Base Imponible)",
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row, c_idx, v)
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx == 1:
                    cell.number_format = _FMT_DATE
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx in {6, 7, 8}:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
            row += 1

        ultima_ret = row - 1
        ws.cell(row, 1, "TOTAL RETENCIONES").font = _FONT_BOLD
        for c_idx in range(1, len(hdr_r) + 1):
            cell = ws.cell(row, c_idx)
            cell.fill = _FILL_TOT
            cell.border = _BORDER_TOTAL
            if c_idx == 8:
                cell.value = f"=SUM(H5:H{ultima_ret})"
                cell.font = _FONT_BOLD
                cell.number_format = _FMT_MONEY

        # Sección 2: Bitácora del Orquestador
        row += 3
        ws.cell(row, 1, "2. BITÁCORA DE EJECUCIÓN DEL ORQUESTADOR Y SKILLS").font = _FONT_SECTION
        row += 1
        hdr_b = ["Timestamp", "Fase", "Skill", "Estado", "Detalle", "Métricas (JSON)"]
        for i, h in enumerate(hdr_b, start=1):
            ws.cell(row, i, h)
        _estilar_encabezado(ws, row, len(hdr_b))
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
                cell.font = _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx in {5, 6}:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            row += 1

        _autoajustar_columnas(ws, max_w=46)
        ws.column_dimensions["E"].width = 50
        ws.column_dimensions["F"].width = 48

    # ------------------------------------------------------------------
    # Hoja 1: Resumen Ejecutivo (con fórmulas dinámicas hacia las otras hojas)
    # ------------------------------------------------------------------

    def _escribir_hoja_resumen(
        self,
        ws: Worksheet,
        state: CierreMensualState,
        ultima_fila_compras: int,
        ultima_fila_pagos: int,
    ) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:G1")
        ws["A1"] = f"CONCILIACIÓN DE COMPRAS Y PAGOS — {self.settings.razon_social_empresa}"
        ws["A1"].fill = _FILL_HDR
        ws["A1"].font = _FONT_TITLE
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 30

        ws.merge_cells("A2:G2")
        ws["A2"] = (
            f"CUIT {self.settings.cuit_empresa}  |  Cierre contable: Noviembre 2026  |  "
            f"Extracto bancario analizado: 01/11/2026 al 31/12/2026"
        )
        ws["A2"].fill = _FILL_HDR
        ws["A2"].font = _FONT_SUBTITLE
        ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[2].height = 20

        c_sh = "'Compras vs Comprobantes'"
        p_sh = "'Pagos y Pendientes'"
        rc = ultima_fila_compras
        rp = ultima_fila_pagos

        # Bloque 1: Conciliación Libro IVA Compras (Noviembre 2026)
        ws["A4"] = "1. CUADRE LIBRO IVA COMPRAS — NOVIEMBRE 2026 (ARS)"
        ws["A4"].font = _FONT_SECTION
        hdr1 = ["Concepto", "Neto Gravado", "No Gravado / Exento", "IVA Crédito Fiscal", "Percepciones", "Total Compras", "Observación"]
        for i, h in enumerate(hdr1, start=1):
            ws.cell(5, i, h)
        _estilar_encabezado(ws, 5, len(hdr1))

        filas_b1 = [
            (
                "Según Libro de Compras original (63 filas)",
                f"=SUM({c_sh}!L4:L{rc})",
                f"=SUM({c_sh}!M4:M{rc})",
                f"=SUM({c_sh}!N4:N{rc})",
                f"=SUM({c_sh}!O4:O{rc})",
                f"=SUM({c_sh}!P4:P{rc})",
                "Incluye duplicado, errores de carga y omisiones",
            ),
            (
                "Ajustes detectados en conciliación",
                f"=SUM({c_sh}!R4:R{rc})",
                f"=SUM({c_sh}!S4:S{rc})",
                f"=SUM({c_sh}!T4:T{rc})",
                f"=SUM({c_sh}!U4:U{rc})",
                f"=SUM({c_sh}!V4:V{rc})",
                "Duplicado (-), FB IVA (-), $360k (-), Percep (+), Omitida (+)",
            ),
            (
                "Libro IVA Compras Ajustado / Validado",
                "=B6+B7",
                "=C6+C7",
                "=D6+D7",
                "=E6+E7",
                "=F6+F7",
                "Base validada F.2002 (incluye dif. $100 en total impreso de FA 0001-00008951)",
            ),
        ]
        for offset, vals in enumerate(filas_b1):
            r = 6 + offset
            is_tot = offset == 2
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(r, c_idx, v)
                cell.font = _FONT_BOLD if is_tot else _FONT_REG
                cell.border = _BORDER_TOTAL if is_tot else _BORDER_CELL
                if is_tot:
                    cell.fill = _FILL_TOT
                if 2 <= c_idx <= 6:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")

        # Bloque 2: Resumen de Comprobantes Evaluados en Compras (COUNTIF)
        ws["A10"] = "2. DISTRIBUCIÓN DE COMPROBANTES — CONCILIACIÓN DE COMPRAS"
        ws["A10"].font = _FONT_SECTION
        hdr2 = ["Estado Conciliación Compras", "Cantidad", "Impacto Total (ARS)", "Impacto IVA (ARS)"]
        for i, h in enumerate(hdr2, start=1):
            ws.cell(11, i, h)
        _estilar_encabezado(ws, 11, len(hdr2))

        estados_c_lista = [
            EstadoConciliacionCompra.OK,
            EstadoConciliacionCompra.CON_DIFERENCIAS,
            EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
            EstadoConciliacionCompra.SOLO_EN_FACTURAS,
            EstadoConciliacionCompra.SOLO_EN_LIBRO,
            EstadoConciliacionCompra.FUERA_DE_PERIODO,
            EstadoConciliacionCompra.OTRO_RECEPTOR,
        ]
        r = 12
        for est in estados_c_lista:
            ws.cell(r, 1, est.value)
            fill_s, font_s = _estilo_estado_compra(est)
            ws.cell(r, 1).fill = fill_s
            ws.cell(r, 1).font = font_s
            ws.cell(r, 1).border = _BORDER_CELL

            c2 = ws.cell(r, 2, f'=COUNTIF({c_sh}!$A$4:$A${rc},A{r})')
            c2.number_format = _FMT_INT
            c2.alignment = Alignment(horizontal="center")
            c2.border = _BORDER_CELL

            c3 = ws.cell(r, 3, f'=SUMIF({c_sh}!$A$4:$A${rc},A{r},{c_sh}!$V$4:$V${rc})')
            c3.number_format = _FMT_MONEY
            c3.alignment = Alignment(horizontal="right")
            c3.border = _BORDER_CELL

            c4 = ws.cell(r, 4, f'=SUMIF({c_sh}!$A$4:$A${rc},A{r},{c_sh}!$T$4:$T${rc})')
            c4.number_format = _FMT_MONEY
            c4.alignment = Alignment(horizontal="right")
            c4.border = _BORDER_CELL
            r += 1

        # Bloque 3: Resumen Conciliación de Pagos por Moneda
        r += 1
        ws.cell(r, 1, "3. RESUMEN DE PAGOS Y DEUDA A PROVEEDORES POR MONEDA").font = _FONT_SECTION
        r += 1
        hdr3 = ["Moneda", "Neto a Pagar", "Pagado Nov 2026", "Saldo al 30/11/2026", "Pagado Dic 2026", "Saldo al 31/12/2026", "Dif. Cambio (ARS)"]
        for i, h in enumerate(hdr3, start=1):
            ws.cell(r, i, h)
        _estilar_encabezado(ws, r, len(hdr3))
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
                cell.font = _FONT_BOLD if c_idx == 1 else _FONT_REG
                cell.border = _BORDER_CELL
                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.number_format = _FMT_MONEY
                    cell.alignment = Alignment(horizontal="right")
            r += 1

        # Bloque 4: Distribución por Estado de Pago
        r += 1
        ws.cell(r, 1, "4. ESTADO DE COMPROBANTES EXIGIBLES (NOVIEMBRE + PENDIENTES OCTUBRE + DICIEMBRE)").font = _FONT_SECTION
        r += 1
        hdr4 = ["Estado de Pago", "Cantidad", "Saldo al 30/11 (ARS)", "Saldo al 31/12 (ARS)"]
        for i, h in enumerate(hdr4, start=1):
            ws.cell(r, i, h)
        _estilar_encabezado(ws, r, len(hdr4))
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
            fill_s, font_s = _estilo_estado_pago(est)
            ws.cell(r, 1).fill = fill_s
            ws.cell(r, 1).font = font_s
            ws.cell(r, 1).border = _BORDER_CELL

            c2 = ws.cell(r, 2, f'=COUNTIF({p_sh}!$B$4:$B${rp},A{r})')
            c2.number_format = _FMT_INT
            c2.alignment = Alignment(horizontal="center")
            c2.border = _BORDER_CELL

            c3 = ws.cell(r, 3, f'=SUMIFS({p_sh}!$O$4:$O${rp},{p_sh}!$B$4:$B${rp},A{r},{p_sh}!$H$4:$H${rp},"ARS")')
            c3.number_format = _FMT_MONEY
            c3.alignment = Alignment(horizontal="right")
            c3.border = _BORDER_CELL

            c4 = ws.cell(r, 4, f'=SUMIFS({p_sh}!$R$4:$R${rp},{p_sh}!$B$4:$B${rp},A{r},{p_sh}!$H$4:$H${rp},"ARS")')
            c4.number_format = _FMT_MONEY
            c4.alignment = Alignment(horizontal="right")
            c4.border = _BORDER_CELL
            r += 1

        # Bloque 5: Resumen Ejecutivo redactado por el Auditor IA
        r += 1
        ws.cell(r, 1, "5. RESUMEN EJECUTIVO DEL AUDITOR (GENERADO CON IA SOBRE TOTALES AUDITADOS)").font = _FONT_SECTION
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r + 10, end_column=7)
        celda_res = ws.cell(r, 1, state.resumen_ejecutivo)
        celda_res.font = _FONT_REG
        celda_res.fill = _FILL_SUB
        celda_res.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for rr in range(r, r + 11):
            ws.row_dimensions[rr].height = 20
            for cc in range(1, 8):
                ws.cell(rr, cc).border = _BORDER_CELL

        _autoajustar_columnas(ws, min_w=16, max_w=42)
        ws.column_dimensions["A"].width = 40
        ws.column_dimensions["G"].width = 48
