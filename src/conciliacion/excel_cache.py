"""Evaluador e inyector de valores cacheados (<v>) para fórmulas de Excel en .xlsx.

`openpyxl` escribe las fórmulas vivas (<f>) sin precalcular el valor cacheado (<v>).
Excel de escritorio y LibreOffice recalculan al abrir, pero los visores rápidos de
celular (WhatsApp, Gmail, iOS/Android) muestran 0 si falta <v>. Este módulo evalúa
las fórmulas del libro en Python (con Decimal exacto) e inyecta <v> en el XML del
.xlsx preservando intactas todas las fórmulas, estilos y formatos.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

_RE_CELDA = re.compile(r"^(?:'([^']+)'!)?\$?([A-Z]+)\$?(\d+)$")
_RE_RANGO = re.compile(r"^(?:'([^']+)'!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$")
_RE_FUNCION = re.compile(r"^([A-Z]+)\((.*)\)$", re.DOTALL)
_RE_XML_FORMULA = re.compile(
    r'(<c r="([A-Z]+\d+)"[^>]*><f[^>]*>.*?</f>)(?:<v\s*/>|<v>.*?</v>)?(</c>)',
    re.DOTALL,
)


def _a_decimal(val: Any) -> Decimal:
    if isinstance(val, Decimal):
        return val
    if isinstance(val, bool) or val is None:
        return Decimal("0")
    if isinstance(val, (int, float)):
        return Decimal(str(val))
    return Decimal("0")


def _split_args(expr: str) -> list[str]:
    """Separa argumentos por coma respetando paréntesis anidados y comillas dobles."""
    args: list[str] = []
    actual: list[str] = []
    nivel = 0
    en_comillas = False
    for ch in expr:
        if ch == '"':
            en_comillas = not en_comillas
            actual.append(ch)
        elif not en_comillas and ch == "(":
            nivel += 1
            actual.append(ch)
        elif not en_comillas and ch == ")":
            nivel -= 1
            actual.append(ch)
        elif not en_comillas and nivel == 0 and ch == ",":
            args.append("".join(actual).strip())
            actual = []
        else:
            actual.append(ch)
    if actual:
        args.append("".join(actual).strip())
    return args


def _split_terminos(expr: str) -> list[tuple[int, str]]:
    """Separa términos sumados o restados a nivel raíz (fuera de paréntesis y comillas)."""
    terminos: list[tuple[int, str]] = []
    actual: list[str] = []
    signo = 1
    nivel = 0
    en_comillas = False

    for i, ch in enumerate(expr):
        if ch == '"':
            en_comillas = not en_comillas
            actual.append(ch)
        elif not en_comillas and ch == "(":
            nivel += 1
            actual.append(ch)
        elif not en_comillas and ch == ")":
            nivel -= 1
            actual.append(ch)
        elif not en_comillas and nivel == 0 and ch in "+-" and i > 0:
            texto = "".join(actual).strip()
            if texto:
                terminos.append((signo, texto))
            signo = 1 if ch == "+" else -1
            actual = []
        else:
            actual.append(ch)

    texto = "".join(actual).strip()
    if texto:
        terminos.append((signo, texto))
    return terminos


def _coincide_criterio(valor_celda: Any, criterio: Any) -> bool:
    if isinstance(criterio, str) and criterio.startswith("<>"):
        objetivo = criterio[2:]
        return str("" if valor_celda is None else valor_celda) != objetivo
    if isinstance(criterio, str):
        return str("" if valor_celda is None else valor_celda) == criterio
    return valor_celda == criterio


class _EvaluadorWorkbook:
    """Evalúa fórmulas básicas de Excel (SUM, SUMIF, SUMIFS, COUNTIF, COUNTIFS, +/-) con memoización."""

    def __init__(self, wb: openpyxl.Workbook) -> None:
        self._wb = wb
        self._cache: dict[tuple[str, str], Any] = {}
        self._visitando: set[tuple[str, str]] = set()

    def evaluar_celda(self, hoja: str, coord: str) -> Any:
        clave = (hoja, coord)
        if clave in self._cache:
            return self._cache[clave]
        if clave in self._visitando:
            return Decimal("0")

        ws = self._wb[hoja]
        raw = ws[coord].value
        if not (isinstance(raw, str) and raw.startswith("=")):
            self._cache[clave] = raw
            return raw

        self._visitando.add(clave)
        try:
            res = self._evaluar_formula(hoja, raw[1:].strip())
        finally:
            self._visitando.discard(clave)
        self._cache[clave] = res
        return res

    def _valores_rango(self, hoja_actual: str, rango_str: str) -> list[Any]:
        m = _RE_RANGO.match(rango_str.strip())
        if not m:
            raise ValueError(f"Rango no soportado en evaluador de caché: {rango_str}")
        hoja = m.group(1) or hoja_actual
        c1 = column_index_from_string(m.group(2))
        r1 = int(m.group(3))
        c2 = column_index_from_string(m.group(4))
        r2 = int(m.group(5))

        vals: list[Any] = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                coord = f"{get_column_letter(c)}{r}"
                vals.append(self.evaluar_celda(hoja, coord))
        return vals

    def _evaluar_criterio(self, hoja_actual: str, crit_str: str) -> Any:
        s = crit_str.strip()
        if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
            return s[1:-1]
        m = _RE_CELDA.match(s)
        if m:
            hoja = m.group(1) or hoja_actual
            coord = f"{m.group(2)}{m.group(3)}"
            return self.evaluar_celda(hoja, coord)
        return s

    def _evaluar_termino(self, hoja_actual: str, termino: str) -> Decimal:
        t = termino.strip()
        m_fn = _RE_FUNCION.match(t)
        if m_fn:
            nombre = m_fn.group(1).upper()
            args = _split_args(m_fn.group(2))
            if nombre == "SUM":
                total = Decimal("0")
                for arg in args:
                    if ":" in arg:
                        total += sum((_a_decimal(v) for v in self._valores_rango(hoja_actual, arg)), Decimal("0"))
                    else:
                        total += self._evaluar_termino(hoja_actual, arg)
                return total

            if nombre == "COUNTIF" and len(args) == 2:
                vals = self._valores_rango(hoja_actual, args[0])
                crit = self._evaluar_criterio(hoja_actual, args[1])
                return Decimal(sum(1 for v in vals if _coincide_criterio(v, crit)))

            if nombre == "COUNTIFS" and len(args) >= 2 and len(args) % 2 == 0:
                rangos = [self._valores_rango(hoja_actual, args[i]) for i in range(0, len(args), 2)]
                crits = [self._evaluar_criterio(hoja_actual, args[i + 1]) for i in range(0, len(args), 2)]
                n = len(rangos[0])
                return Decimal(
                    sum(
                        1
                        for idx in range(n)
                        if all(_coincide_criterio(rangos[j][idx], crits[j]) for j in range(len(crits)))
                    )
                )

            if nombre == "SUMIF" and len(args) in {2, 3}:
                crit_vals = self._valores_rango(hoja_actual, args[0])
                crit = self._evaluar_criterio(hoja_actual, args[1])
                sum_vals = self._valores_rango(hoja_actual, args[2]) if len(args) == 3 else crit_vals
                return sum(
                    (_a_decimal(sv) for cv, sv in zip(crit_vals, sum_vals) if _coincide_criterio(cv, crit)),
                    Decimal("0"),
                )

            if nombre == "SUMIFS" and len(args) >= 3 and (len(args) - 1) % 2 == 0:
                sum_vals = self._valores_rango(hoja_actual, args[0])
                rangos = [self._valores_rango(hoja_actual, args[i]) for i in range(1, len(args), 2)]
                crits = [self._evaluar_criterio(hoja_actual, args[i + 1]) for i in range(1, len(args), 2)]
                return sum(
                    (
                        _a_decimal(sum_vals[idx])
                        for idx in range(len(sum_vals))
                        if all(_coincide_criterio(rangos[j][idx], crits[j]) for j in range(len(crits)))
                    ),
                    Decimal("0"),
                )

            raise ValueError(f"Función Excel no soportada en evaluador de caché: {nombre}")

        m_cel = _RE_CELDA.match(t)
        if m_cel:
            hoja = m_cel.group(1) or hoja_actual
            coord = f"{m_cel.group(2)}{m_cel.group(3)}"
            return _a_decimal(self.evaluar_celda(hoja, coord))

        return Decimal(t)

    def _evaluar_formula(self, hoja_actual: str, expr: str) -> Decimal:
        total = Decimal("0")
        for signo, termino in _split_terminos(expr):
            total += signo * self._evaluar_termino(hoja_actual, termino)
        return total

    def calcular_todas_las_formulas(self) -> dict[str, dict[str, Decimal]]:
        resultado: dict[str, dict[str, Decimal]] = {}
        for nombre_hoja in self._wb.sheetnames:
            ws = self._wb[nombre_hoja]
            hoja_cache: dict[str, Decimal] = {}
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        hoja_cache[cell.coordinate] = _a_decimal(
                            self.evaluar_celda(nombre_hoja, cell.coordinate)
                        )
            if hoja_cache:
                resultado[nombre_hoja] = hoja_cache
        return resultado


def _mapear_hojas_a_xml(zf: zipfile.ZipFile) -> dict[str, str]:
    """Devuelve {nombre_hoja: 'xl/worksheets/sheetN.xml'} leyendo workbook.xml y sus rels."""
    ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    ns_rel = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
    rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_a_target = {
        rel.attrib["Id"]: rel.attrib["Target"].lstrip("/")
        for rel in rels_root.findall("r:Relationship", ns_rel)
    }

    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    mapa: dict[str, str] = {}
    for sheet in wb_root.findall(".//m:sheets/m:sheet", ns_main):
        nombre = sheet.attrib["name"]
        rid = sheet.attrib[rel_attr]
        target = rid_a_target.get(rid, "")
        if target and not target.startswith("xl/"):
            target = f"xl/{target}"
        if target:
            mapa[nombre] = target
    return mapa


def _formatear_valor_xml(val: Decimal) -> str:
    if val == val.to_integral_value():
        return str(int(val))
    return f"{val.quantize(Decimal('0.01')):.2f}"


def inyectar_cache_formulas(wb: openpyxl.Workbook, xlsx_path: Path) -> int:
    """Calcula todas las fórmulas del libro e inyecta sus valores <v> dentro del .xlsx guardado."""
    evaluador = _EvaluadorWorkbook(wb)
    cache_por_hoja = evaluador.calcular_todas_las_formulas()
    if not cache_por_hoja:
        return 0

    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    celdas_actualizadas = 0

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        mapa_xml = _mapear_hojas_a_xml(zin)
        xml_a_cache = {
            mapa_xml[nombre]: valores
            for nombre, valores in cache_por_hoja.items()
            if nombre in mapa_xml
        }

        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in xml_a_cache:
                    cache_hoja = xml_a_cache[item.filename]
                    xml_txt = data.decode("utf-8")

                    def _reemplazar(m: re.Match[str]) -> str:
                        nonlocal celdas_actualizadas
                        coord = m.group(2)
                        if coord not in cache_hoja:
                            return m.group(0)
                        celdas_actualizadas += 1
                        return f"{m.group(1)}<v>{_formatear_valor_xml(cache_hoja[coord])}</v>{m.group(3)}"

                    xml_txt = _RE_XML_FORMULA.sub(_reemplazar, xml_txt)
                    data = xml_txt.encode("utf-8")
                zout.writestr(item, data)

    tmp_path.replace(xlsx_path)
    return celdas_actualizadas
