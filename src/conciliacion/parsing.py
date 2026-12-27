"""Utilidades deterministas de normalización y parseo contable argentino."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any

from conciliacion.models import Moneda, TipoComprobante

_MESES_MAP: dict[str, int] = {
    "ene": 1, "jan": 1,
    "feb": 2,
    "mar": 3,
    "abr": 4, "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "ago": 8, "aug": 8,
    "sep": 9, "set": 9,
    "oct": 10,
    "nov": 11,
    "dic": 12, "dec": 12,
}

_AFIP_COD_MAP: dict[str, TipoComprobante] = {
    "01": TipoComprobante.FA,
    "001": TipoComprobante.FA,
    "02": TipoComprobante.ND_A,
    "002": TipoComprobante.ND_A,
    "03": TipoComprobante.NC_A,
    "003": TipoComprobante.NC_A,
    "06": TipoComprobante.FB,
    "006": TipoComprobante.FB,
    "07": TipoComprobante.ND_B,
    "007": TipoComprobante.ND_B,
    "08": TipoComprobante.NC_B,
    "008": TipoComprobante.NC_B,
    "11": TipoComprobante.FC,
    "011": TipoComprobante.FC,
    "12": TipoComprobante.ND_C,
    "012": TipoComprobante.ND_C,
    "13": TipoComprobante.NC_C,
    "013": TipoComprobante.NC_C,
}


def normalizar_texto(raw: str | None) -> str:
    """Mayúsculas, sin acentos y espacios simples (para comparaciones y matching)."""
    if not raw:
        return ""
    sin_acentos = "".join(
        ch for ch in unicodedata.normalize("NFKD", str(raw)) if not unicodedata.combining(ch)
    )
    return re.sub(r"\s+", " ", sin_acentos).strip().upper()


def normalizar_cuit(raw: Any) -> str:
    """Normaliza un CUIT a formato XX-XXXXXXXX-X; devuelve '' si no tiene 11 dígitos."""
    if raw is None:
        return ""
    digits = re.sub(r"\D", "", str(raw))
    if len(digits) != 11:
        return ""
    return f"{digits[:2]}-{digits[2:10]}-{digits[10]}"


def cuit_valido(cuit: str) -> bool:
    """Valida el dígito verificador de un CUIT argentino (algoritmo Módulo 11 de AFIP)."""
    digits = re.sub(r"\D", "", cuit)
    if len(digits) != 11:
        return False
    pesos = (5, 4, 3, 2, 7, 6, 5, 4, 3, 2)
    suma = sum(int(d) * p for d, p in zip(digits[:10], pesos))
    resto = 11 - (suma % 11)
    if resto == 11:
        verificador = 0
    elif resto == 10:
        verificador = 9
    else:
        verificador = resto
    return verificador == int(digits[10])


def normalizar_pv_numero(raw_pv: str | int, raw_num: str | int | None = None) -> tuple[str, str]:
    """Normaliza punto de venta (4 dígitos si <= 9999, 5 si no) y número (8 dígitos).

    Acepta tanto un string compuesto ('5-16795', 'A-0005-00016795', '00004-00016291')
    como dos valores separados (pv, num).
    """
    if raw_num is None:
        s = str(raw_pv).strip()
        m = re.search(r"(\d{1,5})\s*[-_/]\s*(\d{1,8})", s)
        if not m:
            return ("", "")
        pv_digits, num_digits = m.group(1), m.group(2)
    else:
        pv_digits = re.sub(r"\D", "", str(raw_pv))
        num_digits = re.sub(r"\D", "", str(raw_num))
        if not pv_digits or not num_digits:
            return ("", "")

    pv_int = int(pv_digits)
    pv_norm = f"{pv_int:04d}" if pv_int <= 9999 else f"{pv_int:05d}"
    num_norm = f"{int(num_digits):08d}"
    return (pv_norm, num_norm)


def normalizar_tipo_comprobante(raw: str | None, *, codigo_afip: str | None = None) -> TipoComprobante:
    """Convierte variantes ('FA', 'Factura A', 'NC A', 'COD. 01', etc.) a TipoComprobante."""
    if codigo_afip:
        cod = re.sub(r"\D", "", codigo_afip)
        if cod in _AFIP_COD_MAP:
            return _AFIP_COD_MAP[cod]

    t = normalizar_texto(raw)
    if not t:
        return TipoComprobante.OTRO

    # Notas de crédito
    if "NOTA DE CREDITO" in t or t.startswith("NC"):
        if t.endswith(" A") or " A " in t or t == "NCA":
            return TipoComprobante.NC_A
        if t.endswith(" B") or " B " in t or t == "NCB":
            return TipoComprobante.NC_B
        if t.endswith(" C") or " C " in t or t == "NCC":
            return TipoComprobante.NC_C
    # Notas de débito
    if "NOTA DE DEBITO" in t or t.startswith("ND"):
        if t.endswith(" A") or " A " in t or t == "NDA":
            return TipoComprobante.ND_A
        if t.endswith(" B") or " B " in t or t == "NDB":
            return TipoComprobante.ND_B
        if t.endswith(" C") or " C " in t or t == "NDC":
            return TipoComprobante.ND_C
    # Facturas (admite prefijo tipo 'FA 0001-00013556')
    if t in {"FA", "FACTURA A", "FACT A", "FACT. (A)", "F A"} or t.startswith("FA ") or "FACTURA A" in t or "(A)" in t:
        return TipoComprobante.FA
    if t in {"FB", "FACTURA B", "FACT B", "FACT. (B)", "F B"} or t.startswith("FB ") or "FACTURA B" in t or "(B)" in t:
        return TipoComprobante.FB
    if t in {"FC", "FACTURA C", "FACT C", "FACT. (C)", "F C"} or t.startswith("FC ") or "FACTURA C" in t or "(C)" in t:
        return TipoComprobante.FC

    return TipoComprobante.OTRO


def normalizar_moneda(raw: str | None) -> Moneda:
    t = normalizar_texto(raw)
    if "USD" in t or "DOLAR" in t or "US$" in t:
        return Moneda.USD
    if "EUR" in t or "EURO" in t:
        return Moneda.EUR
    return Moneda.ARS


def parsear_decimal(raw: Any, *, formato_anglosajon: bool | None = None) -> Decimal:
    """Parsea importes numéricos o strings con formato argentino o anglosajón a Decimal.

    Soporta:
      - int / float / Decimal
      - '$ 1.917.992,75' -> Decimal('1917992.75')
      - '(537.611,37)'   -> Decimal('-537611.37')
      - 'ARS 8,204,783.04' -> Decimal('8204783.04')
      - '1726584,96'     -> Decimal('1726584.96')
      - '2,00%'          -> Decimal('2.00')
    """
    if raw is None:
        return Decimal("0.00")
    if isinstance(raw, Decimal):
        return raw.quantize(Decimal("0.01"))
    if isinstance(raw, (int, float)):
        return Decimal(str(raw)).quantize(Decimal("0.01"))

    s = str(raw).strip()
    if not s:
        return Decimal("0.00")

    negativo = False
    if s.startswith("(") and s.endswith(")"):
        negativo = True
        s = s[1:-1].strip()

    # Remover símbolos de moneda, letras y espacios
    s = re.sub(r"^(ARS|USD|EUR|US\$|\$)\s*", "", s, flags=re.IGNORECASE)
    s = s.replace("%", "").replace(" ", "").strip()
    if s.startswith("-"):
        negativo = True
        s = s[1:]
    elif s.startswith("+"):
        s = s[1:]

    if not s:
        return Decimal("0.00")

    # Detección de separador decimal
    has_comma = "," in s
    has_dot = "." in s
    if formato_anglosajon is True:
        s = s.replace(",", "")
    elif formato_anglosajon is False:
        s = s.replace(".", "").replace(",", ".")
    else:
        if has_comma and has_dot:
            # El último separador define el decimal
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif has_comma:
            # En Argentina la coma suele ser decimal (salvo 3 dígitos exactos tipo 1,000)
            parts = s.split(",")
            if len(parts) == 2 and len(parts[1]) in (1, 2):
                s = s.replace(",", ".")
            elif len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3):
                s = s.replace(",", "")
            else:
                s = s.replace(",", ".")
        elif has_dot:
            # Si hay múltiples puntos, son separadores de miles
            if s.count(".") > 1:
                s = s.replace(".", "")

    try:
        val = Decimal(s)
    except InvalidOperation as exc:
        raise ValueError(f"No se pudo parsear importe decimal: {raw!r}") from exc

    if negativo:
        val = -val
    return val.quantize(Decimal("0.01"))


def parsear_fecha(
    raw: Any,
    *,
    mes_esperado: int | None = None,
    anio_esperado: int | None = None,
) -> tuple[date | None, list[str]]:
    """Parsea fechas de Excel o texto en múltiples formatos y advierte sobre anomalías.

    Devuelve (fecha, lista_de_advertencias).
    """
    avisos: list[str] = []
    if raw is None:
        return (None, avisos)
    if isinstance(raw, datetime):
        return (raw.date(), avisos)
    if isinstance(raw, date):
        return (raw, avisos)

    s = str(raw).strip()
    if not s:
        return (None, avisos)

    # ISO YYYY-MM-DD o YYYY/MM/DD
    m_iso = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        return (date(y, mo, d), avisos)

    # DD-Mon-YYYY (ej. 17-Nov-2026)
    m_mon = re.fullmatch(r"(\d{1,2})[-/\s]([A-Za-z]{3,})[-/\s](\d{2,4})", s)
    if m_mon:
        d = int(m_mon.group(1))
        mes_txt = m_mon.group(2)[:3].lower()
        y = int(m_mon.group(3))
        if y < 100:
            y += 2000
        if mes_txt in _MESES_MAP:
            return (date(y, _MESES_MAP[mes_txt], d), avisos)

    # DD/MM/YYYY o DD/MM/YY (con chequeo de posible MM/DD/YYYY invertido)
    m_dmy = re.fullmatch(r"(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})", s)
    if m_dmy:
        p1, p2, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if y < 100:
            y += 2000
        # Si p2 > 12, claramente vino como MM/DD/YYYY
        if p2 > 12 and p1 <= 12:
            avisos.append(f"Fecha '{s}' en formato MM/DD/YYYY convertida a DD/MM/YYYY.")
            return (date(y, p1, p2), avisos)
        # Si hay contexto de mes esperado (ej. Libro de Noviembre) y p1 == mes_esperado pero p2 != mes_esperado
        # y p2 está lejos del período (ej. '11/05/2026' -> 11 de mayo vs 5 de noviembre)
        if (
            mes_esperado is not None
            and p1 == mes_esperado
            and p2 != mes_esperado
            and p2 <= 12
            and abs(p2 - mes_esperado) > 1
            and (anio_esperado is None or y == anio_esperado)
        ):
            avisos.append(
                f"Fecha ambigua '{s}' interpretada como {p2:02d}/{p1:02d}/{y} "
                f"(posible formato MM/DD/YYYY invertido en período {mes_esperado:02d}/{y})."
            )
            return (date(y, p1, p2), avisos)
        return (date(y, p2, p1), avisos)

    avisos.append(f"No se pudo interpretar la fecha: {s!r}")
    return (None, avisos)
