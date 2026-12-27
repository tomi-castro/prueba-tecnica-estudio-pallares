"""Skill 1: Ingesta y normalización de comprobantes (PDF digitales + escaneados + fotos)."""

from __future__ import annotations

import hashlib
import json
import logging
import re
from decimal import Decimal
from pathlib import Path
from typing import Any

import pymupdf
from pydantic import BaseModel, Field

from conciliacion.models import (
    CierreMensualState,
    Comprobante,
    Hallazgo,
    Moneda,
    Severidad,
    TipoComprobante,
)
from conciliacion.parsing import (
    normalizar_cuit,
    normalizar_moneda,
    normalizar_pv_numero,
    normalizar_texto,
    normalizar_tipo_comprobante,
    parsear_decimal,
    parsear_fecha,
)
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult

logger = logging.getLogger(__name__)


class _ComprobanteVisionSchema(BaseModel):
    """Esquema estructurado que devuelve el Vision LLM para scans e imágenes."""

    tipo_comprobante: str = Field(description="Ej: FA, FB, FC, NC A, ND A")
    punto_venta: str = Field(description="Punto de venta numérico, ej. 0004")
    numero: str = Field(description="Número de comprobante de 8 dígitos, ej. 00016291")
    fecha_emision: str = Field(description="Fecha en formato DD/MM/YYYY")
    cuit_emisor: str = Field(description="CUIT del emisor, ej. 30-12345678-9")
    razon_social_emisor: str = Field(description="Razón social del emisor")
    cuit_receptor: str = Field(default="", description="CUIT del receptor/cliente")
    cae: str = Field(default="", description="Número de CAE de 14 dígitos si figura")
    comprobante_asociado: str = Field(
        default="", description="Si es NC/ND, tipo y número de factura asociada"
    )
    moneda: str = Field(default="ARS", description="ARS, USD o EUR")
    tipo_cambio: float | None = Field(default=None, description="Tipo de cambio numérico solo si figura en la factura; si no, null")
    neto_gravado: float = Field(default=0.0, description="Importe neto gravado numérico (positivo)")
    no_gravado_exento: float = Field(
        default=0.0, description="Importe no gravado / exento / subtotal sin IVA (positivo)"
    )
    iva: float = Field(default=0.0, description="Suma total de IVA discriminado (positivo)")
    percepciones: float = Field(default=0.0, description="Otros tributos / percepciones (positivo)")
    total: float = Field(description="Importe total del comprobante (positivo)")
    observaciones: str = Field(default="", description="Notas relevantes si algo es poco legible")


_VISION_PROMPT = """Sos un asistente contable argentino experto en lectura de comprobantes AFIP/ARCA.
Extraé con máxima precisión todos los datos fiscales de este comprobante (factura, nota de crédito o nota de débito).
Reglas importantes:
- Distinguí correctamente el CUIT del EMISOR (proveedor) del CUIT del RECEPTOR (cliente, habitualmente Distribuidora Andina S.A. 30-63380612-9).
- Si hay varias alícuotas de IVA (ej. 21%, 10,5%, 27%), devolvé en `iva` la SUMA total de todos los importes de IVA.
- En Factura B o Factura C donde no se discrimina IVA, poné `neto_gravado` = "0.00", `iva` = "0.00" y el importe en `no_gravado_exento` y `total`.
- Devolvé los importes con punto decimal y sin separador de miles (ej. "1547224.63"), siempre en valor positivo (incluso en Notas de Crédito).
- Respetá la moneda original del comprobante (ARS, USD o EUR).
"""


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()[:16]


def _extraer_valor_tras_etiqueta(texto: str, patron: str) -> str:
    m = re.search(patron, texto, flags=re.IGNORECASE | re.MULTILINE)
    return m.group(1).strip() if m else ""


def _parsear_afip_estandar(archivo: str, texto: str) -> Comprobante:
    """Parsea la plantilla estándar de comprobante electrónico AFIP/ARCA (con COD. XX)."""
    cod_m = re.search(r"COD\.\s*(\d{2,3})", texto)
    cod = cod_m.group(1) if cod_m else None
    tipo = normalizar_tipo_comprobante(None, codigo_afip=cod)

    # Razón social del emisor: línea inmediatamente posterior a COD. XX
    razon_emisor = ""
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    for idx, l in enumerate(lineas):
        if re.fullmatch(r"COD\.\s*\d{2,3}", l) and idx + 1 < len(lineas):
            razon_emisor = lineas[idx + 1]
            break

    pv_raw = _extraer_valor_tras_etiqueta(texto, r"Punto de Venta:\s*(\d+)")
    num_raw = _extraer_valor_tras_etiqueta(texto, r"Comp\.\s*Nro:\s*(\d+)")
    pv, num = normalizar_pv_numero(pv_raw, num_raw)

    fecha_raw = _extraer_valor_tras_etiqueta(texto, r"Fecha de Emisi[oó]n:\s*([^\n]+)")
    fecha, _ = parsear_fecha(fecha_raw)

    cuits = re.findall(r"CUIT:\s*(\d{2}-\d{8}-\d|\d{11})", texto)
    cuit_emisor = normalizar_cuit(cuits[0]) if len(cuits) >= 1 else ""
    cuit_receptor = normalizar_cuit(cuits[1]) if len(cuits) >= 2 else ""

    moneda_raw = _extraer_valor_tras_etiqueta(texto, r"Moneda:\s*([^\n]+)")
    moneda = normalizar_moneda(moneda_raw) if moneda_raw else Moneda.ARS

    tc_raw = _extraer_valor_tras_etiqueta(texto, r"Tipo de cambio:\s*([\d\.,]+)")
    tipo_cambio = parsear_decimal(tc_raw, formato_anglosajon=False) if tc_raw else None

    asoc_raw = _extraer_valor_tras_etiqueta(texto, r"Comprobante asociado:\s*([^\n]+)")
    asoc_norm = ""
    if asoc_raw:
        asoc_tipo = normalizar_tipo_comprobante(asoc_raw)
        asoc_pv, asoc_num = normalizar_pv_numero(asoc_raw)
        asoc_norm = f"{asoc_tipo.value} {asoc_pv}-{asoc_num}" if (asoc_pv and asoc_num) else asoc_raw

    cae = _extraer_valor_tras_etiqueta(texto, r"CAE\s*N[°º]?:\s*(\d+)")

    # Totales (usamos la última ocurrencia para PDFs multipágina)
    def _ultimo_monto(patron: str) -> Decimal:
        matches = re.findall(patron, texto, flags=re.IGNORECASE | re.MULTILINE)
        if not matches:
            return Decimal("0.00")
        return parsear_decimal(matches[-1], formato_anglosajon=False)

    neto = _ultimo_monto(r"Importe Neto Gravado:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    subtotal = _ultimo_monto(r"^Subtotal:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    no_grav = _ultimo_monto(r"Importe No Gravado[^:]*:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    exento = _ultimo_monto(r"Importe Operaciones Exentas[^:]*:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    percepciones = _ultimo_monto(r"Importe Otros Tributos:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    total = _ultimo_monto(r"Importe Total:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")

    # Sumar todas las alícuotas de IVA del bloque de totales (ej. 27%, 21%, 10,5%)
    iva_matches = re.findall(
        r"^IVA\s+\d+(?:[,\.]\d+)?%:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)",
        texto,
        flags=re.IGNORECASE | re.MULTILINE,
    )
    iva = sum((parsear_decimal(m, formato_anglosajon=False) for m in iva_matches), Decimal("0.00"))

    no_gravado_total = (no_grav + exento).quantize(Decimal("0.01"))
    obs: list[str] = []
    if tipo in {TipoComprobante.FB, TipoComprobante.FC} and neto == Decimal("0.00") and subtotal > Decimal("0.00"):
        no_gravado_total = subtotal
        if tipo == TipoComprobante.FB:
            obs.append("Factura B emitida a Responsable Inscripto: no discrimina IVA computable.")

    return Comprobante(
        archivo=archivo,
        metodo_extraccion="pymupdf_afip",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=cuit_emisor,
        razon_social_emisor=razon_emisor,
        cuit_receptor=cuit_receptor,
        cae=cae,
        comprobante_asociado=asoc_norm,
        moneda=moneda,
        tipo_cambio=tipo_cambio,
        neto_gravado=neto,
        no_gravado_exento=no_gravado_total,
        iva=iva,
        percepciones=percepciones,
        total=total,
        observaciones=obs,
    )


def _parsear_erp_moderno(archivo: str, texto: str) -> Comprobante:
    """Parsea plantilla ERP con 'FACT. (A) N° ...', fecha 'DD-Mon-YYYY' y formato anglosajón."""
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    razon_emisor = lineas[0] if lineas else ""

    m_num = re.search(r"FACT\.\s*\(([ABC])\)\s*N[°º]?\s*[A-Z]?-?(\d{1,5})-(\d{1,8})", texto, re.IGNORECASE)
    letra = m_num.group(1).upper() if m_num else "A"
    tipo = normalizar_tipo_comprobante(f"FACTURA {letra}")
    pv, num = normalizar_pv_numero(m_num.group(2), m_num.group(3)) if m_num else ("", "")

    fecha_raw = _extraer_valor_tras_etiqueta(texto, r"Fecha:\s*([^\n]+)")
    fecha, _ = parsear_fecha(fecha_raw)

    cuit_emisor_raw = _extraer_valor_tras_etiqueta(texto, r"C\.U\.I\.T\.?\s*([\d-]+)")
    cuit_rec_raw = _extraer_valor_tras_etiqueta(texto, r"Cliente:[\s\S]{0,120}?CUIT\s*([\d-]+)")

    m_mon = re.search(r"TOTAL A PAGAR\s*\n?\s*(ARS|USD|EUR)", texto, re.IGNORECASE)
    moneda = normalizar_moneda(m_mon.group(1)) if m_mon else Moneda.ARS

    neto_raw = _extraer_valor_tras_etiqueta(texto, r"Base imponible\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)")
    iva_raw = _extraer_valor_tras_etiqueta(texto, r"I\.V\.A\.\s*\([^\)]+\)\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)")
    total_raw = _extraer_valor_tras_etiqueta(texto, r"TOTAL A PAGAR\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)")
    cae = _extraer_valor_tras_etiqueta(texto, r"C\.A\.E\.?:\s*(\d+)")

    return Comprobante(
        archivo=archivo,
        metodo_extraccion="pymupdf_erp",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(cuit_emisor_raw),
        razon_social_emisor=razon_emisor,
        cuit_receptor=normalizar_cuit(cuit_rec_raw),
        cae=cae,
        moneda=moneda,
        neto_gravado=parsear_decimal(neto_raw, formato_anglosajon=True),
        iva=parsear_decimal(iva_raw, formato_anglosajon=True),
        total=parsear_decimal(total_raw, formato_anglosajon=True),
    )


def _parsear_formato_simple(archivo: str, texto: str) -> Comprobante:
    """Parsea plantilla simple con 'FACTURA A Nº ...', 'Fecha YYYY/MM/DD' y emisor al pie."""
    m_hdr = re.search(r"FACTURA\s+([ABC])\s+N[º°]?\s*(\d{1,5})-(\d{1,8})", texto, re.IGNORECASE)
    letra = m_hdr.group(1).upper() if m_hdr else "A"
    tipo = normalizar_tipo_comprobante(f"FACTURA {letra}")
    pv, num = normalizar_pv_numero(m_hdr.group(2), m_hdr.group(3)) if m_hdr else ("", "")

    fecha_raw = _extraer_valor_tras_etiqueta(texto, r"Fecha\s+(\d{4}/\d{2}/\d{2}|\d{2}/\d{2}/\d{4})")
    fecha, _ = parsear_fecha(fecha_raw)

    cuit_rec_raw = _extraer_valor_tras_etiqueta(texto, r"C\.U\.I\.T\.:\s*([\d-]+)")
    cuit_emisor_raw = _extraer_valor_tras_etiqueta(texto, r"^CUIT\s+([\d-]+)")

    # Emisor figura en la línea anterior a 'CUIT <emisor>'
    razon_emisor = ""
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    for idx, l in enumerate(lineas):
        if l.startswith("CUIT ") and idx > 0:
            razon_emisor = lineas[idx - 1].split(" - ")[0].strip()
            break

    neto_raw = _extraer_valor_tras_etiqueta(texto, r"^Neto:\s*\n?\s*([\d\.,]+)")
    iva_raw = _extraer_valor_tras_etiqueta(texto, r"^IVA\s+[\d,\.]+%:\s*\n?\s*([\d\.,]+)")
    total_raw = _extraer_valor_tras_etiqueta(texto, r"^Total:\s*\n?\s*([\d\.,]+)")
    cae = _extraer_valor_tras_etiqueta(texto, r"^CAE\s+(\d+)")

    return Comprobante(
        archivo=archivo,
        metodo_extraccion="pymupdf_simple",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(cuit_emisor_raw),
        razon_social_emisor=razon_emisor,
        cuit_receptor=normalizar_cuit(cuit_rec_raw),
        cae=cae,
        moneda=Moneda.ARS,
        neto_gravado=parsear_decimal(neto_raw, formato_anglosajon=False),
        iva=parsear_decimal(iva_raw, formato_anglosajon=False),
        total=parsear_decimal(total_raw, formato_anglosajon=False),
    )


def _schema_a_comprobante(archivo: str, data: _ComprobanteVisionSchema) -> Comprobante:
    pv, num = normalizar_pv_numero(data.punto_venta, data.numero)
    fecha, _ = parsear_fecha(data.fecha_emision)
    tipo = normalizar_tipo_comprobante(data.tipo_comprobante)
    asoc_norm = ""
    if data.comprobante_asociado:
        at = normalizar_tipo_comprobante(data.comprobante_asociado)
        apv, anum = normalizar_pv_numero(data.comprobante_asociado)
        asoc_norm = f"{at.value} {apv}-{anum}" if (apv and anum) else data.comprobante_asociado

    tc = (
        parsear_decimal(data.tipo_cambio)
        if data.tipo_cambio is not None and data.tipo_cambio > 0
        else None
    )
    obs = [data.observaciones] if data.observaciones.strip() else []
    return Comprobante(
        archivo=archivo,
        metodo_extraccion="vision_llm",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(data.cuit_emisor),
        razon_social_emisor=data.razon_social_emisor.strip(),
        cuit_receptor=normalizar_cuit(data.cuit_receptor),
        cae=re.sub(r"\D", "", data.cae),
        comprobante_asociado=asoc_norm,
        moneda=normalizar_moneda(data.moneda),
        tipo_cambio=tc,
        neto_gravado=parsear_decimal(data.neto_gravado),
        no_gravado_exento=parsear_decimal(data.no_gravado_exento),
        iva=parsear_decimal(data.iva),
        percepciones=parsear_decimal(data.percepciones),
        total=parsear_decimal(data.total),
        observaciones=obs,
    )


def _agrupar_paginas_por_comprobante(paginas: list[str]) -> list[str]:
    """Separa páginas de un PDF cuando contiene múltiples comprobantes distintos (ej. 2 facturas en 1 PDF).

    Si todas las páginas comparten el mismo (Punto de Venta, Comp. Nro) —aunque vengan
    desordenadas como Hoja 2/2 antes que Hoja 1/2— las combina en un solo bloque.
    """
    if len(paginas) <= 1:
        return paginas

    grupos: dict[tuple[str, str], list[str]] = {}
    orden: list[tuple[str, str]] = []
    sin_clave: list[str] = []

    for pg in paginas:
        pv_m = re.search(r"Punto de Venta:\s*(\d+)", pg, re.IGNORECASE)
        num_m = re.search(r"Comp\.\s*Nro:\s*(\d+)", pg, re.IGNORECASE)
        if pv_m and num_m:
            clave = normalizar_pv_numero(pv_m.group(1), num_m.group(1))
            if clave not in grupos:
                grupos[clave] = []
                orden.append(clave)
            grupos[clave].append(pg)
        else:
            sin_clave.append(pg)

    if len(grupos) <= 1:
        return ["\n".join(paginas)]

    resultado = ["\n".join(grupos[clave]) for clave in orden]
    if sin_clave:
        resultado[-1] += "\n" + "\n".join(sin_clave)
    return resultado


def _es_remito_no_fiscal(texto: str) -> bool:
    t = normalizar_texto(texto)
    return (
        "DOCUMENTO NO VALIDO COMO FACTURA" in t
        or bool(re.search(r"\bCOD\.\s*91\b", t))
        or ("\nREMITO\n" in f"\n{t}\n")
    )


def _validar_cuadre(comp: Comprobante) -> tuple[bool, Decimal]:
    suma = (comp.neto_gravado + comp.no_gravado_exento + comp.iva + comp.percepciones).quantize(
        Decimal("0.01")
    )
    dif = (comp.total - suma).quantize(Decimal("0.01"))
    ok = (
        comp.total > Decimal("0.00")
        and bool(comp.cuit_emisor)
        and bool(comp.punto_venta)
        and bool(comp.numero)
        and comp.fecha is not None
        and abs(dif) <= Decimal("0.05")
    )
    return (ok, dif)


class FacturasSkill(BaseSkill):
    metadata = SkillMetadata(
        name="facturas",
        description="Extrae y normaliza comprobantes de data/facturas/ (texto embebido + Vision LLM).",
        fase="ingesta",
        uses_llm=True,
        depends_on=[],
    )

    @property
    def _cache_path(self) -> Path:
        return self.settings.base_dir / ".cache" / "facturas_vision.json"

    def _cargar_cache(self) -> dict[str, dict[str, Any]]:
        if not self._cache_path.exists():
            return {}
        try:
            return json.loads(self._cache_path.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _guardar_cache(self, cache: dict[str, dict[str, Any]]) -> None:
        self._cache_path.parent.mkdir(parents=True, exist_ok=True)
        self._cache_path.write_text(
            json.dumps(cache, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _extraer_con_vision(
        self,
        path: Path,
        cache: dict[str, dict[str, Any]],
    ) -> Comprobante | None:
        cache_key = f"{path.name}:{_sha256(path)}"
        if cache_key in cache:
            comp = Comprobante.model_validate(cache[cache_key])
            comp.metodo_extraccion = "vision_llm_cache"
            return comp

        if not self.llm.enabled:
            return None

        if path.suffix.lower() == ".pdf":
            # Renderizar primera página escaneada a PNG (180 DPI) acelera y estabiliza Vision LLM
            doc = pymupdf.open(path)
            try:
                file_bytes = doc[0].get_pixmap(dpi=180).tobytes("png")
            finally:
                doc.close()
            mime = "image/png"
        elif path.suffix.lower() == ".png":
            file_bytes = path.read_bytes()
            mime = "image/png"
        else:
            file_bytes = path.read_bytes()
            mime = "image/jpeg"

        extracted = self.llm.extract_structured(
            prompt=_VISION_PROMPT,
            response_schema=_ComprobanteVisionSchema,
            file_bytes=file_bytes,
            mime_type=mime,
        )
        if extracted is None:
            return None

        comp = _schema_a_comprobante(path.name, extracted)
        cache[cache_key] = comp.model_dump(mode="json")
        self._guardar_cache(cache)
        return comp

    def run(self, state: CierreMensualState) -> SkillResult:
        facturas_dir = self.settings.facturas_dir
        if not facturas_dir.exists():
            return SkillResult(
                skill_name=self.metadata.name,
                ok=False,
                resumen=f"No existe el directorio {facturas_dir}.",
                errores=[f"Directorio inexistente: {facturas_dir}"],
            )

        archivos = sorted(
            p for p in facturas_dir.iterdir() if p.is_file() and not p.name.startswith(".")
        )
        cache = self._cargar_cache()

        digitales_ok = 0
        vision_ok = 0
        corruptos = 0
        remitos_descartados = 0
        pendientes_vision: list[dict[str, Any]] = []
        casos_escalamiento: list[dict[str, Any]] = []
        vistos_por_clave: dict[str, str] = {}
        anio_cierre, mes_cierre = (int(x) for x in self.settings.periodo_cierre.split("-"))

        for path in archivos:
            ext = path.suffix.lower()
            extraidos_archivo: list[Comprobante] = []

            if ext in {".jpg", ".jpeg", ".png"}:
                comp = self._extraer_con_vision(path, cache)
                if comp is not None:
                    vision_ok += 1
                    extraidos_archivo.append(comp)
                else:
                    pendientes_vision.append({"archivo": path.name, "motivo": "imagen_sin_llm"})
                    continue
            elif ext == ".pdf":
                try:
                    doc = pymupdf.open(path)
                except Exception as exc:
                    corruptos += 1
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.CRITICA,
                            categoria="ARCHIVO_CORRUPTO",
                            descripcion=(
                                f"No se pudo abrir '{path.name}' (archivo PDF corrupto o truncado)."
                            ),
                            referencia=path.name,
                            accion_sugerida="Solicitar reenvío del comprobante legible al proveedor.",
                        )
                    )
                    continue

                paginas = [pg.get_text("text").strip() for pg in doc]
                doc.close()
                texto_completo = "\n".join(paginas).strip()

                if len(texto_completo) < 30:
                    # PDF escaneado (solo imagen)
                    comp = self._extraer_con_vision(path, cache)
                    if comp is not None:
                        vision_ok += 1
                        extraidos_archivo.append(comp)
                    else:
                        pendientes_vision.append({"archivo": path.name, "motivo": "pdf_escaneado_sin_llm"})
                        continue
                else:
                    bloques = _agrupar_paginas_por_comprobante(paginas)
                    if len(bloques) > 1:
                        state.hallazgos.append(
                            Hallazgo(
                                origen_skill=self.metadata.name,
                                severidad=Severidad.INFO,
                                categoria="PDF_MULTICOMPROBANTE",
                                descripcion=(
                                    f"El archivo '{path.name}' contiene {len(bloques)} comprobantes "
                                    "distintos combinados en un solo PDF; fueron separados automáticamente."
                                ),
                                referencia=path.name,
                            )
                        )
                    for idx_b, bloque in enumerate(bloques, start=1):
                        if _es_remito_no_fiscal(bloque):
                            remitos_descartados += 1
                            state.hallazgos.append(
                                Hallazgo(
                                    origen_skill=self.metadata.name,
                                    severidad=Severidad.INFO,
                                    categoria="DOCUMENTO_NO_FISCAL_REMITO",
                                    descripcion=(
                                        f"'{path.name}' es un Remito (COD. 91 - Documento no válido como factura). "
                                        "Se excluye del universo de comprobantes fiscales."
                                    ),
                                    referencia=path.name,
                                )
                            )
                            continue

                        etiqueta_archivo = f"{path.name}#p{idx_b}" if len(bloques) > 1 else path.name
                        if "COD." in bloque:
                            comp = _parsear_afip_estandar(etiqueta_archivo, bloque)
                        elif "BASE IMPONIBLE" in normalizar_texto(bloque) and "TOTAL A PAGAR" in normalizar_texto(bloque):
                            comp = _parsear_erp_moderno(etiqueta_archivo, bloque)
                        else:
                            comp = _parsear_formato_simple(etiqueta_archivo, bloque)

                        cuadra, dif = _validar_cuadre(comp)
                        if cuadra:
                            digitales_ok += 1
                        elif (
                            comp.total > Decimal("0.00")
                            and comp.cuit_emisor
                            and comp.punto_venta
                            and comp.numero
                            and comp.fecha is not None
                        ):
                            # Todos los campos digitales se leyeron bien pero el PDF mismo suma distinto
                            digitales_ok += 1
                            comp.observaciones.append(
                                f"Error aritmético propio en el PDF: Neto+NoGrav+IVA+Percep difiere del Total en {dif:,.2f}."
                            )
                            state.hallazgos.append(
                                Hallazgo(
                                    origen_skill=self.metadata.name,
                                    severidad=Severidad.CRITICA,
                                    categoria="ERROR_ARITMETICO_FACTURA",
                                    descripcion=(
                                        f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} "
                                        f"({comp.razon_social_emisor}, '{etiqueta_archivo}'): "
                                        f"la suma de conceptos ({comp.total - dif:,.2f}) difiere del Total "
                                        f"impreso ({comp.total:,.2f}) en {dif:,.2f}."
                                    ),
                                    referencia=etiqueta_archivo,
                                    monto_impacto=dif,
                                    accion_sugerida="Verificar con el proveedor y controlar el importe efectivamente abonado.",
                                )
                            )
                        else:
                            comp.confianza = 0.5
                            comp.observaciones.append(
                                f"Revisión requerida en extracción digital (dif. cuadre={dif:,.2f})."
                            )
                            casos_escalamiento.append({"archivo": path.name, "motivo": "cuadre_digital_fallido"})

                        extraidos_archivo.append(comp)
            else:
                continue

            for comp in extraidos_archivo:
                # Validación de receptor
                if comp.cuit_receptor and comp.cuit_receptor != self.settings.cuit_empresa:
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.CRITICA,
                            categoria="COMPROBANTE_OTRO_RECEPTOR",
                            descripcion=(
                                f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} "
                                f"({comp.archivo}) emitido al CUIT {comp.cuit_receptor}, "
                                f"no corresponde a {self.settings.razon_social_empresa} ({self.settings.cuit_empresa})."
                            ),
                            referencia=comp.archivo,
                            monto_impacto=comp.total,
                            accion_sugerida="No computar en Libro IVA Compras y devolver al proveedor.",
                        )
                    )

                # Detección de archivo duplicado físico (mismo comprobante en 2 archivos)
                clave = comp.clave_comprobante
                if clave in vistos_por_clave and comp.punto_venta and comp.numero:
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.ADVERTENCIA,
                            categoria="ARCHIVO_FACTURA_DUPLICADO",
                            descripcion=(
                                f"Archivo '{comp.archivo}' es duplicado físico de '{vistos_por_clave[clave]}' "
                                f"({comp.tipo.value} {comp.punto_venta}-{comp.numero}, {comp.razon_social_emisor}). "
                                "Se conserva una sola instancia para la conciliación."
                            ),
                            referencia=f"{comp.archivo} == {vistos_por_clave[clave]}",
                            monto_impacto=comp.total,
                        )
                    )
                    continue
                vistos_por_clave[clave] = comp.archivo

                # Detección de comprobante fuera del período de cierre
                if comp.fecha and (comp.fecha.year != anio_cierre or comp.fecha.month != mes_cierre):
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.ADVERTENCIA,
                            categoria="COMPROBANTE_FUERA_PERIODO",
                            descripcion=(
                                f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} "
                                f"({comp.razon_social_emisor}, '{comp.archivo}') tiene fecha "
                                f"{comp.fecha.strftime('%d/%m/%Y')}, fuera de {self.settings.periodo_cierre}."
                            ),
                            referencia=comp.archivo,
                            monto_impacto=comp.total,
                            accion_sugerida="Verificar imputación al período correspondiente.",
                        )
                    )

                state.comprobantes.append(comp)

        if pendientes_vision:
            nombres = ", ".join(c["archivo"] for c in pendientes_vision)
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.ADVERTENCIA,
                    categoria="PENDIENTE_VISION_LLM",
                    descripcion=(
                        f"{len(pendientes_vision)} archivo(s) escaneado(s)/imagen requieren GEMINI_API_KEY "
                        f"para extracción multimodal: {nombres}."
                    ),
                    referencia="data/facturas/",
                    accion_sugerida="Configurar GEMINI_API_KEY en .env y re-ejecutar.",
                )
            )

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Facturas procesadas: {len(state.comprobantes)} comprobantes fiscales únicos "
                f"({digitales_ok} digitales, {vision_ok} visión LLM, {remitos_descartados} remito(s), "
                f"{corruptos} corrupto(s), {len(pendientes_vision)} pendiente(s) de visión LLM)."
            ),
            metricas={
                "archivos_totales": len(archivos),
                "comprobantes_unicos": len(state.comprobantes),
                "digitales_ok": digitales_ok,
                "vision_ok": vision_ok,
                "remitos_descartados": remitos_descartados,
                "corruptos": corruptos,
                "pendientes_vision": len(pendientes_vision),
            },
            requiere_escalamiento=bool(casos_escalamiento),
            casos_ambiguos=casos_escalamiento,
        )

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        if not self.llm.enabled:
            return SkillResult(
                skill_name=self.metadata.name,
                ok=True,
                resumen=f"Escalamiento omitido (LLM inactivo) para {len(casos)} comprobante(s).",
                metricas={"reprocesados": 0},
            )

        cache = self._cargar_cache()
        reprocesados = 0
        por_archivo = {c.archivo: idx for idx, c in enumerate(state.comprobantes)}

        for caso in casos:
            nombre = caso["archivo"]
            path = self.settings.facturas_dir / nombre
            if not path.exists():
                continue
            comp_vision = self._extraer_con_vision(path, cache)
            if comp_vision is not None and nombre in por_archivo:
                state.comprobantes[por_archivo[nombre]] = comp_vision
                reprocesados += 1

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"Escalamiento multimodal reprocesó {reprocesados}/{len(casos)} comprobante(s).",
            metricas={"reprocesados": reprocesados},
        )
