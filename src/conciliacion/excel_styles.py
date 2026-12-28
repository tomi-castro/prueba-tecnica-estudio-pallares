"""Paleta contable, estilos y helpers de formato para los reportes Excel (openpyxl)."""

from __future__ import annotations

from decimal import Decimal

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from conciliacion.models import EstadoConciliacionCompra, EstadoPago, Severidad

_NAVY = "1F4E79"
_SUBHEADER = "D9E1F2"
_TOTAL_BG = "EDEDED"
_ZEBRA = "F9FAFC"

FILL_OK = PatternFill("solid", fgColor="E2EFDA")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
FILL_CRIT = PatternFill("solid", fgColor="FCE4D6")
FILL_INFO = PatternFill("solid", fgColor="DDEBF7")
FILL_HDR = PatternFill("solid", fgColor=_NAVY)
FILL_SUB = PatternFill("solid", fgColor=_SUBHEADER)
FILL_TOT = PatternFill("solid", fgColor=_TOTAL_BG)
FILL_ZEBRA = PatternFill("solid", fgColor=_ZEBRA)

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="E8EEF5")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color=_NAVY)
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1F1F1F")
FONT_REG = Font(name="Calibri", size=10, color="1F1F1F")
FONT_CRIT = Font(name="Calibri", size=10, bold=True, color="9C0006")
FONT_OK = Font(name="Calibri", size=10, bold=True, color="274E13")
FONT_WARN = Font(name="Calibri", size=10, bold=True, color="7F6000")

_THIN = Side(style="thin", color="D0D7DE")
_MED_NAVY = Side(style="medium", color=_NAVY)
BORDER_CELL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
BORDER_TOTAL = Border(top=_THIN, bottom=_MED_NAVY, left=_THIN, right=_THIN)

FMT_MONEY = '#,##0.00;(#,##0.00);"-"'
FMT_INT = "#,##0"
FMT_DATE = "DD/MM/YYYY"


def a_float(val: Decimal) -> float:
    return float(val)


def escribir_banner_hoja(ws: Worksheet, rango: str, titulo: str, *, altura: int = 28) -> None:
    """Aplica el encabezado principal combinado de una hoja del libro contable."""
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(rango)
    ws["A1"] = titulo
    ws["A1"].fill = FILL_HDR
    ws["A1"].font = FONT_TITLE
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = altura


def estilar_encabezado(ws: Worksheet, fila: int, columnas: int) -> None:
    ws.row_dimensions[fila].height = 28
    for c in range(1, columnas + 1):
        cell = ws.cell(fila, c)
        cell.fill = FILL_HDR
        cell.font = FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_CELL


def autoajustar_columnas(ws: Worksheet, *, min_w: int = 10, max_w: int = 44) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                max_len = max(max_len, 15)
                continue
            if cell.row <= 2 and len(s) > 45:
                continue
            longest_line = max((len(line) for line in s.splitlines()), default=0)
            max_len = max(max_len, longest_line)
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 3, max_w))


def estilo_estado_compra(estado: EstadoConciliacionCompra) -> tuple[PatternFill, Font]:
    if estado == EstadoConciliacionCompra.OK:
        return (FILL_OK, FONT_OK)
    if estado in {
        EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
        EstadoConciliacionCompra.SOLO_EN_LIBRO,
        EstadoConciliacionCompra.SOLO_EN_FACTURAS,
    }:
        return (FILL_CRIT, FONT_CRIT)
    if estado == EstadoConciliacionCompra.CON_DIFERENCIAS:
        return (FILL_WARN, FONT_WARN)
    return (FILL_INFO, FONT_REG)


def estilo_estado_pago(estado: EstadoPago) -> tuple[PatternFill, Font]:
    if estado == EstadoPago.PAGADA:
        return (FILL_OK, FONT_OK)
    if estado in {EstadoPago.PENDIENTE, EstadoPago.PAGO_DUPLICADO, EstadoPago.PAGO_RECHAZADO}:
        return (FILL_CRIT, FONT_CRIT)
    if estado in {EstadoPago.PAGADA_PARCIAL, EstadoPago.SALDO_A_FAVOR}:
        return (FILL_WARN, FONT_WARN)
    return (FILL_INFO, FONT_REG)


def estilo_severidad(sev: Severidad) -> tuple[PatternFill, Font]:
    if sev == Severidad.CRITICA:
        return (FILL_CRIT, FONT_CRIT)
    if sev == Severidad.ADVERTENCIA:
        return (FILL_WARN, FONT_WARN)
    return (FILL_INFO, FONT_REG)
