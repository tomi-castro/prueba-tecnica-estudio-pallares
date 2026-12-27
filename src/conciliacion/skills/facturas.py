"""Skill 1: Ingesta y normalización de comprobantes (PDF digitales + escaneados + fotos)."""

from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass, field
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

_EXTENSIONES_IMAGEN = {".jpg", ".jpeg", ".png"}
_MIN_TEXTO_DIGITAL = 30
_TOLERANCIA_CUADRE = Decimal("0.05")
_DPI_VISION_PDF = 180


# ===========================================================================
# 1. Esquema estructurado y prompt para Vision LLM (PDFs escaneados y fotos)
# ===========================================================================


class _ComprobanteVisionSchema(BaseModel):
    """Esquema estructurado que devuelve Gemini Vision para scans e imágenes."""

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
    tipo_cambio: float | None = Field(
        default=None, description="Tipo de cambio numérico solo si figura en la factura; si no, null"
    )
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
- En Factura B o Factura C donde no se discrimina IVA, poné `neto_gravado` = 0, `iva` = 0 y el importe en `no_gravado_exento` y `total`.
- Devolvé los importes numéricos siempre en valor positivo (incluso en Notas de Crédito).
- Respetá la moneda original del comprobante (ARS, USD o EUR).
"""


# ===========================================================================
# 2. Utilidades puras de extracción, agrupación y validación
# ===========================================================================


def _sha256_corto(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()[:16]


def _extraer_regex(texto: str, patron: str) -> str:
    m = re.search(patron, texto, flags=re.IGNORECASE | re.MULTILINE)
    return m.group(1).strip() if m else ""


def _ultimo_monto(texto: str, patron: str, *, anglosajon: bool = False) -> Decimal:
    """Devuelve el último importe que coincide con el patrón (útil en PDFs multipágina)."""
    matches = re.findall(patron, texto, flags=re.IGNORECASE | re.MULTILINE)
    return parsear_decimal(matches[-1], formato_anglosajon=anglosajon) if matches else Decimal("0.00")


def _normalizar_comprobante_asociado(raw: str) -> str:
    if not raw.strip():
        return ""
    tipo = normalizar_tipo_comprobante(raw)
    pv, num = normalizar_pv_numero(raw)
    return f"{tipo.value} {pv}-{num}" if (pv and num) else raw.strip()


def _preparar_bytes_vision(path: Path) -> tuple[bytes, str]:
    """Convierte la primera página de un PDF escaneado a PNG (180 DPI) o lee la imagen."""
    ext = path.suffix.lower()
    if ext == ".pdf":
        doc = pymupdf.open(path)
        try:
            return (doc[0].get_pixmap(dpi=_DPI_VISION_PDF).tobytes("png"), "image/png")
        finally:
            doc.close()
    mime = "image/png" if ext == ".png" else "image/jpeg"
    return (path.read_bytes(), mime)


def _es_remito_no_fiscal(texto: str) -> bool:
    t = normalizar_texto(texto)
    return (
        "DOCUMENTO NO VALIDO COMO FACTURA" in t
        or bool(re.search(r"\bCOD\.\s*91\b", t))
        or ("\nREMITO\n" in f"\n{t}\n")
    )


def _agrupar_paginas_por_comprobante(paginas: list[str]) -> list[str]:
    """Separa páginas cuando un PDF combina varios comprobantes (ej. 2 facturas en 1 PDF).

    Si todas las páginas comparten (Punto de Venta, Comp. Nro) —aunque vengan invertidas
    como Hoja 2/2 antes que Hoja 1/2— las une en un único bloque.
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

    bloques = ["\n".join(grupos[clave]) for clave in orden]
    if sin_clave:
        bloques[-1] += "\n" + "\n".join(sin_clave)
    return bloques


def _datos_basicos_completos(comp: Comprobante) -> bool:
    return (
        comp.total > Decimal("0.00")
        and bool(comp.cuit_emisor)
        and bool(comp.punto_venta)
        and bool(comp.numero)
        and comp.fecha is not None
    )


def _validar_cuadre(comp: Comprobante) -> tuple[bool, Decimal]:
    suma = (comp.neto_gravado + comp.no_gravado_exento + comp.iva + comp.percepciones).quantize(
        Decimal("0.01")
    )
    dif = (comp.total - suma).quantize(Decimal("0.01"))
    ok = _datos_basicos_completos(comp) and abs(dif) <= _TOLERANCIA_CUADRE
    return (ok, dif)


# ===========================================================================
# 3. Parsers deterministas para las 3 plantillas de PDF digitales + Vision
# ===========================================================================


def _parsear_afip_estandar(archivo: str, texto: str) -> Comprobante:
    """Plantilla estándar de comprobante electrónico AFIP/ARCA (con COD. XX)."""
    cod = _extraer_regex(texto, r"COD\.\s*(\d{2,3})") or None
    tipo = normalizar_tipo_comprobante(None, codigo_afip=cod)

    # Razón social del emisor: línea inmediatamente posterior a 'COD. XX'
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    razon_emisor = next(
        (lineas[i + 1] for i, l in enumerate(lineas[:-1]) if re.fullmatch(r"COD\.\s*\d{2,3}", l)),
        "",
    )

    pv, num = normalizar_pv_numero(
        _extraer_regex(texto, r"Punto de Venta:\s*(\d+)"),
        _extraer_regex(texto, r"Comp\.\s*Nro:\s*(\d+)"),
    )
    fecha, _ = parsear_fecha(_extraer_regex(texto, r"Fecha de Emisi[oó]n:\s*([^\n]+)"))

    cuits = re.findall(r"CUIT:\s*(\d{2}-\d{8}-\d|\d{11})", texto)
    cuit_emisor = normalizar_cuit(cuits[0]) if len(cuits) >= 1 else ""
    cuit_receptor = normalizar_cuit(cuits[1]) if len(cuits) >= 2 else ""

    moneda_raw = _extraer_regex(texto, r"Moneda:\s*([^\n]+)")
    moneda = normalizar_moneda(moneda_raw) if moneda_raw else Moneda.ARS

    tc_raw = _extraer_regex(texto, r"Tipo de cambio:\s*([\d\.,]+)")
    tipo_cambio = parsear_decimal(tc_raw, formato_anglosajon=False) if tc_raw else None

    neto = _ultimo_monto(texto, r"Importe Neto Gravado:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    subtotal = _ultimo_monto(texto, r"^Subtotal:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    no_grav = _ultimo_monto(texto, r"Importe No Gravado[^:]*:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    exento = _ultimo_monto(texto, r"Importe Operaciones Exentas[^:]*:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    percepciones = _ultimo_monto(texto, r"Importe Otros Tributos:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")
    total = _ultimo_monto(texto, r"Importe Total:\s*(?:\$|USD|EUR)?\s*\n?\s*([\d\.,]+)")

    # Sumar todas las alícuotas de IVA discriminadas (27%, 21%, 10,5%)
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
        cae=_extraer_regex(texto, r"CAE\s*N[°º]?:\s*(\d+)"),
        comprobante_asociado=_normalizar_comprobante_asociado(
            _extraer_regex(texto, r"Comprobante asociado:\s*([^\n]+)")
        ),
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
    """Plantilla ERP con 'FACT. (A) N° ...', fecha 'DD-Mon-YYYY' y formato anglosajón."""
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    razon_emisor = lineas[0] if lineas else ""

    m_num = re.search(
        r"FACT\.\s*\(([ABC])\)\s*N[°º]?\s*[A-Z]?-?(\d{1,5})-(\d{1,8})", texto, re.IGNORECASE
    )
    tipo = normalizar_tipo_comprobante(f"FACTURA {m_num.group(1).upper()}" if m_num else "FA")
    pv, num = normalizar_pv_numero(m_num.group(2), m_num.group(3)) if m_num else ("", "")

    fecha, _ = parsear_fecha(_extraer_regex(texto, r"Fecha:\s*([^\n]+)"))
    moneda_raw = _extraer_regex(texto, r"TOTAL A PAGAR\s*\n?\s*(ARS|USD|EUR)")

    return Comprobante(
        archivo=archivo,
        metodo_extraccion="pymupdf_erp",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(_extraer_regex(texto, r"C\.U\.I\.T\.?\s*([\d-]+)")),
        razon_social_emisor=razon_emisor,
        cuit_receptor=normalizar_cuit(
            _extraer_regex(texto, r"Cliente:[\s\S]{0,120}?CUIT\s*([\d-]+)")
        ),
        cae=_extraer_regex(texto, r"C\.A\.E\.?:\s*(\d+)"),
        moneda=normalizar_moneda(moneda_raw) if moneda_raw else Moneda.ARS,
        neto_gravado=_ultimo_monto(
            texto, r"Base imponible\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)", anglosajon=True
        ),
        iva=_ultimo_monto(
            texto, r"I\.V\.A\.\s*\([^\)]+\)\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)", anglosajon=True
        ),
        total=_ultimo_monto(
            texto, r"TOTAL A PAGAR\s*\n?\s*(?:ARS|USD|EUR|\$)?\s*([\d,\.]+)", anglosajon=True
        ),
    )


def _parsear_formato_simple(archivo: str, texto: str) -> Comprobante:
    """Plantilla simple con 'FACTURA A Nº ...', fecha 'YYYY/MM/DD' y emisor al pie."""
    m_hdr = re.search(r"FACTURA\s+([ABC])\s+N[º°]?\s*(\d{1,5})-(\d{1,8})", texto, re.IGNORECASE)
    tipo = normalizar_tipo_comprobante(f"FACTURA {m_hdr.group(1).upper()}" if m_hdr else "FA")
    pv, num = normalizar_pv_numero(m_hdr.group(2), m_hdr.group(3)) if m_hdr else ("", "")

    fecha, _ = parsear_fecha(
        _extraer_regex(texto, r"Fecha\s+(\d{4}/\d{2}/\d{2}|\d{2}/\d{2}/\d{4})")
    )

    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    razon_emisor = next(
        (lineas[i - 1].split(" - ")[0].strip() for i, l in enumerate(lineas) if i > 0 and l.startswith("CUIT ")),
        "",
    )

    return Comprobante(
        archivo=archivo,
        metodo_extraccion="pymupdf_simple",
        fecha=fecha,
        tipo=tipo,
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(_extraer_regex(texto, r"^CUIT\s+([\d-]+)")),
        razon_social_emisor=razon_emisor,
        cuit_receptor=normalizar_cuit(_extraer_regex(texto, r"C\.U\.I\.T\.:\s*([\d-]+)")),
        cae=_extraer_regex(texto, r"^CAE\s+(\d+)"),
        moneda=Moneda.ARS,
        neto_gravado=_ultimo_monto(texto, r"^Neto:\s*\n?\s*([\d\.,]+)"),
        iva=_ultimo_monto(texto, r"^IVA\s+[\d,\.]+%:\s*\n?\s*([\d\.,]+)"),
        total=_ultimo_monto(texto, r"^Total:\s*\n?\s*([\d\.,]+)"),
    )


def _parsear_bloque_digital(etiqueta_archivo: str, bloque: str) -> Comprobante:
    """Selecciona la plantilla adecuada para un bloque de texto extraído de un PDF."""
    if "COD." in bloque:
        return _parsear_afip_estandar(etiqueta_archivo, bloque)
    bloque_norm = normalizar_texto(bloque)
    if "BASE IMPONIBLE" in bloque_norm and "TOTAL A PAGAR" in bloque_norm:
        return _parsear_erp_moderno(etiqueta_archivo, bloque)
    return _parsear_formato_simple(etiqueta_archivo, bloque)


def _schema_a_comprobante(archivo: str, data: _ComprobanteVisionSchema) -> Comprobante:
    """Convierte la respuesta tipada de Gemini Vision al modelo de dominio Comprobante."""
    pv, num = normalizar_pv_numero(data.punto_venta, data.numero)
    fecha, _ = parsear_fecha(data.fecha_emision)
    tc = (
        parsear_decimal(data.tipo_cambio)
        if data.tipo_cambio is not None and data.tipo_cambio > 0
        else None
    )
    return Comprobante(
        archivo=archivo,
        metodo_extraccion="vision_llm",
        fecha=fecha,
        tipo=normalizar_tipo_comprobante(data.tipo_comprobante),
        punto_venta=pv,
        numero=num,
        cuit_emisor=normalizar_cuit(data.cuit_emisor),
        razon_social_emisor=data.razon_social_emisor.strip(),
        cuit_receptor=normalizar_cuit(data.cuit_receptor),
        cae=re.sub(r"\D", "", data.cae),
        comprobante_asociado=_normalizar_comprobante_asociado(data.comprobante_asociado),
        moneda=normalizar_moneda(data.moneda),
        tipo_cambio=tc,
        neto_gravado=parsear_decimal(data.neto_gravado),
        no_gravado_exento=parsear_decimal(data.no_gravado_exento),
        iva=parsear_decimal(data.iva),
        percepciones=parsear_decimal(data.percepciones),
        total=parsear_decimal(data.total),
        observaciones=[data.observaciones] if data.observaciones.strip() else [],
    )


# ===========================================================================
# 4. Skill principal
# ===========================================================================


@dataclass
class _ContadoresIngesta:
    digitales_ok: int = 0
    vision_ok: int = 0
    corruptos: int = 0
    remitos_descartados: int = 0
    pendientes_vision: list[dict[str, Any]] = field(default_factory=list)
    casos_escalamiento: list[dict[str, Any]] = field(default_factory=list)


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
        self._cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")

    def _registrar_hallazgo(
        self,
        state: CierreMensualState,
        severidad: Severidad,
        categoria: str,
        descripcion: str,
        *,
        referencia: str = "",
        monto: Decimal | None = None,
        accion: str = "",
    ) -> None:
        state.hallazgos.append(
            Hallazgo(
                origen_skill=self.metadata.name,
                severidad=severidad,
                categoria=categoria,
                descripcion=descripcion,
                referencia=referencia,
                monto_impacto=monto,
                accion_sugerida=accion,
            )
        )

    def _extraer_con_vision(
        self,
        path: Path,
        cache: dict[str, dict[str, Any]],
    ) -> Comprobante | None:
        cache_key = f"{path.name}:{_sha256_corto(path)}"
        if cache_key in cache:
            comp = Comprobante.model_validate(cache[cache_key])
            comp.metodo_extraccion = "vision_llm_cache"
            return comp

        if not self.llm.enabled:
            return None

        file_bytes, mime = _preparar_bytes_vision(path)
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

    def _procesar_bloques_digitales(
        self,
        path: Path,
        paginas: list[str],
        state: CierreMensualState,
        cont: _ContadoresIngesta,
    ) -> list[Comprobante]:
        bloques = _agrupar_paginas_por_comprobante(paginas)
        if len(bloques) > 1:
            self._registrar_hallazgo(
                state,
                Severidad.INFO,
                "PDF_MULTICOMPROBANTE",
                f"El archivo '{path.name}' contiene {len(bloques)} comprobantes distintos combinados en un solo PDF; fueron separados automáticamente.",
                referencia=path.name,
            )

        resultado: list[Comprobante] = []
        for idx, bloque in enumerate(bloques, start=1):
            if _es_remito_no_fiscal(bloque):
                cont.remitos_descartados += 1
                self._registrar_hallazgo(
                    state,
                    Severidad.INFO,
                    "DOCUMENTO_NO_FISCAL_REMITO",
                    f"'{path.name}' es un Remito (COD. 91 - Documento no válido como factura). Se excluye del universo de comprobantes fiscales.",
                    referencia=path.name,
                )
                continue

            etiqueta = f"{path.name}#p{idx}" if len(bloques) > 1 else path.name
            comp = _parsear_bloque_digital(etiqueta, bloque)
            cuadra, dif = _validar_cuadre(comp)

            if cuadra:
                cont.digitales_ok += 1
            elif _datos_basicos_completos(comp):
                # Todos los campos se extrajeron bien, pero el propio PDF suma distinto al Total impreso
                cont.digitales_ok += 1
                comp.observaciones.append(
                    f"Error aritmético propio en el PDF: Neto+NoGrav+IVA+Percep difiere del Total en {dif:,.2f}."
                )
                self._registrar_hallazgo(
                    state,
                    Severidad.CRITICA,
                    "ERROR_ARITMETICO_FACTURA",
                    (
                        f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} "
                        f"({comp.razon_social_emisor}, '{etiqueta}'): la suma de conceptos "
                        f"({comp.total - dif:,.2f}) difiere del Total impreso ({comp.total:,.2f}) en {dif:,.2f}."
                    ),
                    referencia=etiqueta,
                    monto=dif,
                    accion="Verificar con el proveedor y controlar el importe efectivamente abonado.",
                )
            else:
                comp.confianza = 0.5
                comp.observaciones.append(
                    f"Revisión requerida en extracción digital (dif. cuadre={dif:,.2f})."
                )
                cont.casos_escalamiento.append({"archivo": path.name, "motivo": "cuadre_digital_fallido"})

            resultado.append(comp)
        return resultado

    def _procesar_archivo(
        self,
        path: Path,
        state: CierreMensualState,
        cache: dict[str, dict[str, Any]],
        cont: _ContadoresIngesta,
    ) -> list[Comprobante]:
        ext = path.suffix.lower()

        if ext in _EXTENSIONES_IMAGEN:
            comp = self._extraer_con_vision(path, cache)
            if comp is not None:
                cont.vision_ok += 1
                return [comp]
            cont.pendientes_vision.append({"archivo": path.name, "motivo": "imagen_sin_llm"})
            return []

        if ext != ".pdf":
            return []

        try:
            doc = pymupdf.open(path)
        except Exception:
            cont.corruptos += 1
            self._registrar_hallazgo(
                state,
                Severidad.CRITICA,
                "ARCHIVO_CORRUPTO",
                f"No se pudo abrir '{path.name}' (archivo PDF corrupto o truncado).",
                referencia=path.name,
                accion="Solicitar reenvío del comprobante legible al proveedor.",
            )
            return []

        paginas = [pg.get_text("text").strip() for pg in doc]
        doc.close()

        if len("\n".join(paginas).strip()) < _MIN_TEXTO_DIGITAL:
            comp = self._extraer_con_vision(path, cache)
            if comp is not None:
                cont.vision_ok += 1
                return [comp]
            cont.pendientes_vision.append({"archivo": path.name, "motivo": "pdf_escaneado_sin_llm"})
            return []

        return self._procesar_bloques_digitales(path, paginas, state, cont)

    def _validar_y_registrar(
        self,
        comp: Comprobante,
        state: CierreMensualState,
        vistos_por_clave: dict[str, str],
        periodo: tuple[int, int],
    ) -> None:
        # 1. Validar que el comprobante esté emitido a Distribuidora Andina S.A.
        if comp.cuit_receptor and comp.cuit_receptor != self.settings.cuit_empresa:
            self._registrar_hallazgo(
                state,
                Severidad.CRITICA,
                "COMPROBANTE_OTRO_RECEPTOR",
                (
                    f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} ({comp.archivo}) "
                    f"emitido al CUIT {comp.cuit_receptor}, no corresponde a "
                    f"{self.settings.razon_social_empresa} ({self.settings.cuit_empresa})."
                ),
                referencia=comp.archivo,
                monto=comp.total,
                accion="No computar en Libro IVA Compras y devolver al proveedor.",
            )

        # 2. Deduplicar archivos físicos del mismo comprobante (ej. PDF digital + escaneo repetido)
        clave = comp.clave_comprobante
        if clave in vistos_por_clave and comp.punto_venta and comp.numero:
            self._registrar_hallazgo(
                state,
                Severidad.ADVERTENCIA,
                "ARCHIVO_FACTURA_DUPLICADO",
                (
                    f"Archivo '{comp.archivo}' es duplicado físico de '{vistos_por_clave[clave]}' "
                    f"({comp.tipo.value} {comp.punto_venta}-{comp.numero}, {comp.razon_social_emisor}). "
                    "Se conserva una sola instancia para la conciliación."
                ),
                referencia=f"{comp.archivo} == {vistos_por_clave[clave]}",
                monto=comp.total,
            )
            return
        vistos_por_clave[clave] = comp.archivo

        # 3. Advertir comprobantes con fecha fuera del período de cierre
        anio_cierre, mes_cierre = periodo
        if comp.fecha and (comp.fecha.year != anio_cierre or comp.fecha.month != mes_cierre):
            self._registrar_hallazgo(
                state,
                Severidad.ADVERTENCIA,
                "COMPROBANTE_FUERA_PERIODO",
                (
                    f"Comprobante {comp.tipo.value} {comp.punto_venta}-{comp.numero} "
                    f"({comp.razon_social_emisor}, '{comp.archivo}') tiene fecha "
                    f"{comp.fecha.strftime('%d/%m/%Y')}, fuera de {self.settings.periodo_cierre}."
                ),
                referencia=comp.archivo,
                monto=comp.total,
                accion="Verificar imputación al período correspondiente.",
            )

        state.comprobantes.append(comp)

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
        cont = _ContadoresIngesta()
        vistos_por_clave: dict[str, str] = {}
        anio, mes = (int(x) for x in self.settings.periodo_cierre.split("-"))

        for path in archivos:
            for comp in self._procesar_archivo(path, state, cache, cont):
                self._validar_y_registrar(comp, state, vistos_por_clave, (anio, mes))

        if cont.pendientes_vision:
            nombres = ", ".join(c["archivo"] for c in cont.pendientes_vision)
            self._registrar_hallazgo(
                state,
                Severidad.ADVERTENCIA,
                "PENDIENTE_VISION_LLM",
                (
                    f"{len(cont.pendientes_vision)} archivo(s) escaneado(s)/imagen requieren "
                    f"GEMINI_API_KEY para extracción multimodal: {nombres}."
                ),
                referencia="data/facturas/",
                accion="Configurar GEMINI_API_KEY en .env y re-ejecutar.",
            )

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Facturas procesadas: {len(state.comprobantes)} comprobantes fiscales únicos "
                f"({cont.digitales_ok} digitales, {cont.vision_ok} visión LLM, "
                f"{cont.remitos_descartados} remito(s), {cont.corruptos} corrupto(s), "
                f"{len(cont.pendientes_vision)} pendiente(s) de visión LLM)."
            ),
            metricas={
                "archivos_totales": len(archivos),
                "comprobantes_unicos": len(state.comprobantes),
                "digitales_ok": cont.digitales_ok,
                "vision_ok": cont.vision_ok,
                "remitos_descartados": cont.remitos_descartados,
                "corruptos": cont.corruptos,
                "pendientes_vision": len(cont.pendientes_vision),
            },
            requiere_escalamiento=bool(cont.casos_escalamiento),
            casos_ambiguos=cont.casos_escalamiento,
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
            path = self.settings.facturas_dir / caso["archivo"]
            if not path.exists():
                continue
            comp_vision = self._extraer_con_vision(path, cache)
            if comp_vision is not None and caso["archivo"] in por_archivo:
                state.comprobantes[por_archivo[caso["archivo"]]] = comp_vision
                reprocesados += 1

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=f"Escalamiento multimodal reprocesó {reprocesados}/{len(casos)} comprobante(s).",
            metricas={"reprocesados": reprocesados},
        )
