"""Skill 4: Conciliación entre Comprobantes recibidos y Libro IVA Compras."""

from __future__ import annotations

import hashlib
import json
import re
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field

from conciliacion.models import (
    CierreMensualState,
    Comprobante,
    Cotizacion,
    EstadoConciliacionCompra,
    Hallazgo,
    ItemConciliacionCompra,
    Moneda,
    RegistroLibro,
    Severidad,
    TipoComprobante,
)
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult

_TOLERANCIA_CUADRE_PDF = Decimal("0.05")
_TOLERANCIA_CONVERSION_FX = Decimal("0.50")
_TOLERANCIA_TC_BNA = Decimal("1.00")
_TOLERANCIA_MATCH_MONTO = Decimal("1.00")
_UMBRAL_CRITICO_DIF = Decimal("1.00")


# ===========================================================================
# 1. Esquemas estructurados y prompt para diagnósticos contables IA
# ===========================================================================


class _DiagnosticoCompraItem(BaseModel):
    clave: str = Field(description="Clave exacta del ítem recibido")
    diagnostico: str = Field(
        description="Explicación contable concisa en español (1-2 oraciones) con la acción sugerida para el cierre de noviembre"
    )


class _LoteDiagnosticosCompra(BaseModel):
    diagnosticos: list[_DiagnosticoCompraItem]


_PROMPT_DIAGNOSTICO_COMPRAS = """Sos un contador público argentino senior revisando la conciliación del Libro IVA Compras de noviembre 2026 para Distribuidora Andina S.A. (Responsable Inscripto).
Te paso una lista en JSON de las discrepancias detectadas entre el Libro IVA Compras y los comprobantes recibidos.
Para cada ítem devolvé un diagnóstico claro y conciso (1 a 2 oraciones) que explique el impacto fiscal/contable y la acción concreta a tomar antes de presentar el Libro IVA Digital y el F.2002.
No inventes números: basate exclusivamente en los datos proporcionados."""


# ===========================================================================
# 2. Utilidades puras de cotizaciones y comparación columna por columna
# ===========================================================================


def _buscar_tc_bna(
    cotizaciones: list[Cotizacion],
    fecha: date | None,
) -> tuple[Decimal | None, date | None]:
    """Busca la cotización USD BNA vendedor de la fecha o del último día hábil anterior."""
    if not fecha or not cotizaciones:
        return (None, None)
    anteriores = [c for c in cotizaciones if c.fecha <= fecha]
    if not anteriores:
        return (None, None)
    elegida = max(anteriores, key=lambda c: c.fecha)
    return (elegida.vendedor, elegida.fecha)


def _extraer_tc_observaciones(observaciones: str) -> Decimal | None:
    """Extrae un tipo de cambio anotado en la columna Observaciones del Libro (ej. 'TC 1.450,00')."""
    m_tc = re.search(r"TC(?:\s+BNA)?\s+([\d\.,]+)", observaciones, re.IGNORECASE)
    if not m_tc:
        return None
    tc_txt = m_tc.group(1).replace(".", "").replace(",", ".")
    try:
        return Decimal(tc_txt)
    except Exception:
        return None


def _comparar_en_ars(
    reg: RegistroLibro,
    comp: Comprobante,
    signo: Decimal,
    diffs: list[str],
) -> tuple[Decimal, Decimal, Decimal, Decimal, Decimal]:
    """Compara un comprobante en ARS contra el Libro y devuelve los 5 ajustes fiscales."""
    ajuste_neto = Decimal("0.00")
    ajuste_ng = Decimal("0.00")
    ajuste_iva = Decimal("0.00")
    ajuste_perc = Decimal("0.00")
    dif_total = Decimal("0.00")

    # En Factura B a RI no corresponde computar IVA; el PDF tiene neto=0, iva=0, ng=total
    neto_esp = (signo * comp.neto_gravado).quantize(Decimal("0.01"))
    ng_esp = (signo * comp.no_gravado_exento).quantize(Decimal("0.01"))
    iva_esp = (signo * comp.iva).quantize(Decimal("0.01"))
    perc_esp = (signo * comp.percepciones).quantize(Decimal("0.01"))
    suma_pdf = (neto_esp + ng_esp + iva_esp + perc_esp).quantize(Decimal("0.01"))
    tot_esp = (signo * comp.total).quantize(Decimal("0.01"))

    if abs(tot_esp - suma_pdf) > _TOLERANCIA_CUADRE_PDF:
        diffs.append(
            f"Comprobante con error aritmético interno: componentes suman {suma_pdf:,.2f} "
            f"pero el Total impreso es {tot_esp:,.2f} (dif. {tot_esp - suma_pdf:,.2f})"
        )

    if reg.neto_gravado != neto_esp:
        ajuste_neto = (neto_esp - reg.neto_gravado).quantize(Decimal("0.01"))
        diffs.append(f"Neto Gravado: Libro={reg.neto_gravado:,.2f} vs PDF={neto_esp:,.2f}")
    if reg.no_gravado_exento != ng_esp:
        ajuste_ng = (ng_esp - reg.no_gravado_exento).quantize(Decimal("0.01"))
        diffs.append(f"No Gravado/Exento: Libro={reg.no_gravado_exento:,.2f} vs PDF={ng_esp:,.2f}")
    if reg.iva != iva_esp:
        ajuste_iva = (iva_esp - reg.iva).quantize(Decimal("0.01"))
        if comp.tipo == TipoComprobante.FB and reg.iva != Decimal("0.00"):
            diffs.append(
                f"IVA indebido en Factura B: Libro computó {reg.iva:,.2f} de crédito fiscal "
                f"pero una FB no discrimina IVA (ajuste {ajuste_iva:,.2f})"
            )
        else:
            diffs.append(f"IVA: Libro={reg.iva:,.2f} vs PDF={iva_esp:,.2f} (dif. {ajuste_iva:,.2f})")
    if reg.percepciones != perc_esp:
        ajuste_perc = (perc_esp - reg.percepciones).quantize(Decimal("0.01"))
        diffs.append(
            f"Percepciones: Libro={reg.percepciones:,.2f} vs PDF={perc_esp:,.2f} (ajuste {ajuste_perc:,.2f})"
        )
    if reg.total != tot_esp:
        dif_total = (tot_esp - reg.total).quantize(Decimal("0.01"))
        diffs.append(f"Total: Libro={reg.total:,.2f} vs PDF={tot_esp:,.2f} (ajuste {dif_total:,.2f})")

    return (ajuste_neto, ajuste_ng, ajuste_iva, ajuste_perc, dif_total)


def _comparar_moneda_extranjera(
    reg: RegistroLibro,
    comp: Comprobante,
    signo: Decimal,
    cotizaciones: list[Cotizacion],
    diffs: list[str],
) -> Decimal:
    """Valida la conversión a ARS de un comprobante en USD o EUR y devuelve la diferencia total."""
    dif_total = Decimal("0.00")
    tc_libro = _extraer_tc_observaciones(reg.observaciones)
    tc_aplicado = comp.tipo_cambio or tc_libro

    if comp.moneda == Moneda.USD:
        tc_bna, fecha_bna = _buscar_tc_bna(cotizaciones, comp.fecha)
        if comp.tipo_cambio is not None:
            esperado_ars = (signo * comp.total * comp.tipo_cambio).quantize(Decimal("0.01"))
            if abs(reg.total - esperado_ars) > _TOLERANCIA_CONVERSION_FX:
                dif_total = (esperado_ars - reg.total).quantize(Decimal("0.01"))
                diffs.append(
                    f"Conversión USD s/TC factura ({comp.tipo_cambio}): esperado {esperado_ars:,.2f} "
                    f"vs Libro {reg.total:,.2f}"
                )
            if tc_bna and abs(comp.tipo_cambio - tc_bna) > _TOLERANCIA_TC_BNA:
                fecha_bna_str = fecha_bna.strftime("%d/%m/%Y") if fecha_bna else ""
                diffs.append(
                    f"Nota FX USD: se usó TC impreso en factura ({comp.tipo_cambio:,.2f}) vs "
                    f"TC BNA vendedor del {fecha_bna_str} ({tc_bna:,.2f}); "
                    "verificar criterio fiscal RG 1415/Ley IVA"
                )
        elif tc_bna is not None:
            esperado_ars = (signo * comp.total * tc_bna).quantize(Decimal("0.01"))
            if abs(reg.total - esperado_ars) > _TOLERANCIA_CONVERSION_FX:
                dif_total = (esperado_ars - reg.total).quantize(Decimal("0.01"))
                diffs.append(
                    f"Conversión USD s/TC BNA ({tc_bna}): esperado {esperado_ars:,.2f} "
                    f"vs Libro {reg.total:,.2f}"
                )
    elif comp.moneda == Moneda.EUR and tc_aplicado:
        esperado_ars = (signo * comp.total * tc_aplicado).quantize(Decimal("0.01"))
        if abs(reg.total - esperado_ars) > _TOLERANCIA_CONVERSION_FX:
            dif_total = (esperado_ars - reg.total).quantize(Decimal("0.01"))
            diffs.append(
                f"Conversión EUR s/TC {tc_aplicado}: esperado {esperado_ars:,.2f} vs Libro {reg.total:,.2f}"
            )

    return dif_total


def _comparar_par(
    reg: RegistroLibro,
    comp: Comprobante,
    cotizaciones: list[Cotizacion],
    *,
    diferencias_clave: list[str] | None = None,
) -> ItemConciliacionCompra:
    """Compara columna por columna un RegistroLibro contra su Comprobante respaldo."""
    diffs: list[str] = list(diferencias_clave or [])
    signo = Decimal("-1") if comp.es_nota_credito else Decimal("1")

    ajuste_neto = Decimal("0.00")
    ajuste_ng = Decimal("0.00")
    ajuste_iva = Decimal("0.00")
    ajuste_perc = Decimal("0.00")
    dif_total = Decimal("0.00")

    if reg.fecha != comp.fecha:
        diffs.append(f"Fecha difiere: Libro={reg.fecha} vs Comprobante={comp.fecha}")

    if comp.moneda == Moneda.ARS:
        ajuste_neto, ajuste_ng, ajuste_iva, ajuste_perc, dif_total = _comparar_en_ars(
            reg, comp, signo, diffs
        )
    else:
        dif_total = _comparar_moneda_extranjera(reg, comp, signo, cotizaciones, diffs)

    estado = EstadoConciliacionCompra.CON_DIFERENCIAS if diffs else EstadoConciliacionCompra.OK
    return ItemConciliacionCompra(
        clave=comp.clave_comprobante,
        estado=estado,
        registro_libro=reg,
        comprobante=comp,
        ajuste_neto=ajuste_neto,
        ajuste_no_gravado=ajuste_ng,
        ajuste_iva=ajuste_iva,
        ajuste_percepciones=ajuste_perc,
        diferencia_total=dif_total,
        diferencias_detalle=diffs,
    )


# ===========================================================================
# 3. Skill principal
# ===========================================================================


class ConciliacionComprasSkill(BaseSkill):
    metadata = SkillMetadata(
        name="conciliacion_compras",
        description=(
            "Cruza comprobantes extraídos contra el Libro de Compras de noviembre "
            "para detectar omisiones, duplicados y diferencias de importes/datos fiscales."
        ),
        fase="conciliacion_compras",
        uses_llm=True,
        depends_on=["facturas", "libro_compras"],
    )

    @property
    def _cache_path(self) -> Path:
        return self.settings.base_dir / ".cache" / "compras_diagnosticos.json"

    # ------------------------------------------------------------------
    # Sub-etapas del cruce determinista
    # ------------------------------------------------------------------

    def _aislar_duplicados_libro(self, state: CierreMensualState) -> list[RegistroLibro]:
        """Separa filas repetidas dentro del propio Libro de Compras con ajuste negativo completo."""
        por_clave_libro: dict[str, list[RegistroLibro]] = defaultdict(list)
        for reg in state.libro_compras:
            por_clave_libro[reg.clave_comprobante].append(reg)

        registros_activos: list[RegistroLibro] = []
        for clave, filas in por_clave_libro.items():
            registros_activos.append(filas[0])
            for dup in filas[1:]:
                state.conciliacion_compras.append(
                    ItemConciliacionCompra(
                        clave=f"{clave}#fila{dup.fila_excel}",
                        estado=EstadoConciliacionCompra.DUPLICADO_EN_LIBRO,
                        registro_libro=dup,
                        comprobante=None,
                        ajuste_neto=-dup.neto_gravado,
                        ajuste_no_gravado=-dup.no_gravado_exento,
                        ajuste_iva=-dup.iva,
                        ajuste_percepciones=-dup.percepciones,
                        diferencia_total=-dup.total,
                        diferencias_detalle=[
                            f"Registro duplicado en Libro de Compras (fila {dup.fila_excel} repite fila {filas[0].fila_excel})."
                        ],
                    )
                )
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.CRITICA,
                        categoria="DUPLICADO_EN_LIBRO",
                        descripcion=(
                            f"Comprobante {dup.tipo.value} {dup.punto_venta}-{dup.numero} "
                            f"({dup.proveedor}) duplicado en Libro (filas {filas[0].fila_excel} y {dup.fila_excel}) "
                            f"por ARS {dup.total:,.2f}."
                        ),
                        referencia=f"Libro fila {dup.fila_excel}",
                        monto_impacto=-dup.total,
                        accion_sugerida="Eliminar fila duplicada antes de presentar Libro IVA Compras.",
                    )
                )
        return registros_activos

    def _cruzar_exactos(
        self,
        state: CierreMensualState,
        registros_activos: list[RegistroLibro],
        comp_disponibles: dict[str, Comprobante],
        periodo: tuple[int, int],
    ) -> list[RegistroLibro]:
        """Pasada A: Match exacto por clave canónica CUIT|Tipo|PV-Número."""
        anio_cierre, mes_cierre = periodo
        libros_pendientes: list[RegistroLibro] = []

        for reg in registros_activos:
            comp = comp_disponibles.pop(reg.clave_comprobante, None)
            if comp is None:
                libros_pendientes.append(reg)
                continue

            item = _comparar_par(reg, comp, state.cotizaciones)
            # Advertir si factura de otro mes (ej. 28/10) fue incluida en libro de noviembre
            if comp.fecha and (comp.fecha.year != anio_cierre or comp.fecha.month != mes_cierre):
                item.diferencias_detalle.append(
                    f"Comprobante emitido el {comp.fecha.strftime('%d/%m/%Y')} (período anterior) "
                    "registrado en Libro de Noviembre: verificar que no esté duplicado en octubre."
                )
                if item.estado == EstadoConciliacionCompra.OK:
                    item.estado = EstadoConciliacionCompra.CON_DIFERENCIAS
            state.conciliacion_compras.append(item)
        return libros_pendientes

    def _cruzar_aproximados(
        self,
        state: CierreMensualState,
        libros_pendientes: list[RegistroLibro],
        comp_disponibles: dict[str, Comprobante],
    ) -> list[RegistroLibro]:
        """Pasada B: Match aproximado para detectar typos de Punto de Venta o CUIT en el Libro."""
        libros_sin_match: list[RegistroLibro] = []

        for reg in libros_pendientes:
            candidato_clave: str | None = None
            motivo_typo = ""
            for k_comp, comp in comp_disponibles.items():
                if comp.cuit_receptor and comp.cuit_receptor != self.settings.cuit_empresa:
                    continue
                if comp.tipo != reg.tipo or comp.numero != reg.numero:
                    continue
                # Caso 1: mismo CUIT y número, distinto Punto de Venta
                if comp.cuit_emisor == reg.cuit and comp.punto_venta != reg.punto_venta:
                    candidato_clave = k_comp
                    motivo_typo = (
                        f"Error de Punto de Venta en Libro: figura '{reg.punto_venta}' "
                        f"pero el PDF indica '{comp.punto_venta}'."
                    )
                    break
                # Caso 2: mismo PV y número + misma fecha/monto, distinto CUIT
                if (
                    comp.punto_venta == reg.punto_venta
                    and comp.cuit_emisor != reg.cuit
                    and (
                        comp.fecha == reg.fecha
                        or abs(comp.total - abs(reg.total)) <= _TOLERANCIA_MATCH_MONTO
                    )
                ):
                    candidato_clave = k_comp
                    motivo_typo = (
                        f"Error de CUIT en Libro: figura '{reg.cuit}' "
                        f"pero el PDF indica '{comp.cuit_emisor}'."
                    )
                    break

            if candidato_clave is not None:
                comp = comp_disponibles.pop(candidato_clave)
                item = _comparar_par(reg, comp, state.cotizaciones, diferencias_clave=[motivo_typo])
                state.conciliacion_compras.append(item)
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.ADVERTENCIA,
                        categoria="ERROR_DATO_CLAVE_LIBRO",
                        descripcion=f"Fila {reg.fila_excel} ({reg.proveedor}): {motivo_typo}",
                        referencia=f"Libro fila {reg.fila_excel} / {comp.archivo}",
                        accion_sugerida="Corregir el dato en el Libro IVA Compras.",
                    )
                )
            else:
                libros_sin_match.append(reg)
        return libros_sin_match

    def _registrar_solo_en_libro(
        self,
        state: CierreMensualState,
        libros_sin_match: list[RegistroLibro],
    ) -> None:
        """Registra filas del Libro sin comprobante válido (faltante o PDF corrupto)."""
        archivos_corruptos = [
            h.referencia for h in state.hallazgos if h.categoria == "ARCHIVO_CORRUPTO"
        ]
        for reg in libros_sin_match:
            corrupto_match = next(
                (a for a in archivos_corruptos if reg.numero in a and reg.punto_venta in a),
                "",
            )
            if corrupto_match:
                detalle = (
                    f"Registrado en Libro (fila {reg.fila_excel}), pero el comprobante '{corrupto_match}' "
                    "está corrupto/ilegible y no pudo validarse."
                )
            else:
                detalle = (
                    f"Registrado en Libro (fila {reg.fila_excel}) por ARS {reg.total:,.2f} "
                    "sin comprobante respaldo en data/facturas/."
                )

            state.conciliacion_compras.append(
                ItemConciliacionCompra(
                    clave=reg.clave_comprobante,
                    estado=EstadoConciliacionCompra.SOLO_EN_LIBRO,
                    registro_libro=reg,
                    comprobante=None,
                    diferencias_detalle=[detalle],
                )
            )
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.CRITICA,
                    categoria="SIN_RESPALDO_DOCUMENTAL" if not corrupto_match else "RESPALDO_CORRUPTO",
                    descripcion=f"{reg.tipo.value} {reg.punto_venta}-{reg.numero} ({reg.proveedor}): {detalle}",
                    referencia=f"Libro fila {reg.fila_excel}",
                    monto_impacto=reg.total,
                    accion_sugerida="Solicitar copia legible del comprobante al proveedor antes del cierre.",
                )
            )

    def _registrar_comprobantes_sobrantes(
        self,
        state: CierreMensualState,
        comp_disponibles: dict[str, Comprobante],
        periodo: tuple[int, int],
    ) -> None:
        """Clasifica comprobantes recibidos que no están en el Libro (otro receptor, fuera período, omitidos)."""
        anio_cierre, mes_cierre = periodo

        for comp in comp_disponibles.values():
            if comp.cuit_receptor and comp.cuit_receptor != self.settings.cuit_empresa:
                state.conciliacion_compras.append(
                    ItemConciliacionCompra(
                        clave=comp.clave_comprobante,
                        estado=EstadoConciliacionCompra.OTRO_RECEPTOR,
                        comprobante=comp,
                        diferencias_detalle=[
                            f"Emitida al CUIT {comp.cuit_receptor} (no corresponde a {self.settings.razon_social_empresa}). "
                            "Correctamente excluida del Libro."
                        ],
                    )
                )
                continue

            if comp.fecha and (comp.fecha.year != anio_cierre or comp.fecha.month != mes_cierre):
                state.conciliacion_compras.append(
                    ItemConciliacionCompra(
                        clave=comp.clave_comprobante,
                        estado=EstadoConciliacionCompra.FUERA_DE_PERIODO,
                        comprobante=comp,
                        diferencias_detalle=[
                            f"Emitida el {comp.fecha.strftime('%d/%m/%Y')}, fuera de {self.settings.periodo_cierre}. "
                            "Corresponde imputarla al período de emisión."
                        ],
                    )
                )
                continue

            signo = Decimal("-1") if comp.es_nota_credito else Decimal("1")
            state.conciliacion_compras.append(
                ItemConciliacionCompra(
                    clave=comp.clave_comprobante,
                    estado=EstadoConciliacionCompra.SOLO_EN_FACTURAS,
                    comprobante=comp,
                    ajuste_neto=(signo * comp.neto_gravado).quantize(Decimal("0.01")),
                    ajuste_no_gravado=(signo * comp.no_gravado_exento).quantize(Decimal("0.01")),
                    ajuste_iva=(signo * comp.iva).quantize(Decimal("0.01")),
                    ajuste_percepciones=(signo * comp.percepciones).quantize(Decimal("0.01")),
                    diferencia_total=(signo * comp.total).quantize(Decimal("0.01")),
                    diferencias_detalle=[
                        f"Comprobante válido de noviembre ('{comp.archivo}') omitido en el Libro de Compras."
                    ],
                )
            )
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.CRITICA,
                    categoria="FACTURA_OMITIDA_LIBRO",
                    descripcion=(
                        f"{comp.tipo.value} {comp.punto_venta}-{comp.numero} ({comp.razon_social_emisor}, "
                        f"{comp.fecha.strftime('%d/%m/%Y') if comp.fecha else ''}) por {comp.moneda.value} "
                        f"{comp.total:,.2f} existe en data/facturas/ pero falta en el Libro de Compras."
                    ),
                    referencia=comp.archivo,
                    monto_impacto=signo * comp.total,
                    accion_sugerida="Incorporar el comprobante al Libro IVA Compras de noviembre.",
                )
            )

    def _emitir_hallazgos_diferencias(self, state: CierreMensualState) -> None:
        """Emite hallazgos consolidados por diferencias de importe, IVA o percepciones."""
        for item in state.conciliacion_compras:
            if item.estado != EstadoConciliacionCompra.CON_DIFERENCIAS:
                continue
            if item.diferencia_total == Decimal("0.00") and item.ajuste_iva == Decimal("0.00"):
                continue

            sev = (
                Severidad.CRITICA
                if (
                    abs(item.diferencia_total) > _UMBRAL_CRITICO_DIF
                    or abs(item.ajuste_iva) > _UMBRAL_CRITICO_DIF
                )
                else Severidad.INFO
            )
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=sev,
                    categoria="DIFERENCIA_IMPORTE_LIBRO_VS_PDF",
                    descripcion=(
                        f"{item.clave} ({item.registro_libro.proveedor if item.registro_libro else ''}): "
                        + " | ".join(item.diferencias_detalle)
                    ),
                    referencia=(
                        f"Libro fila {item.registro_libro.fila_excel}"
                        if item.registro_libro
                        else item.clave
                    ),
                    monto_impacto=(
                        item.diferencia_total
                        if item.diferencia_total != Decimal("0.00")
                        else item.ajuste_iva
                    ),
                    accion_sugerida="Ajustar importes en Libro IVA Compras según comprobante original.",
                )
            )

    # ------------------------------------------------------------------
    # Puntos de entrada del Orquestador: run() y resolve_escalated()
    # ------------------------------------------------------------------

    def run(self, state: CierreMensualState) -> SkillResult:
        anio_cierre, mes_cierre = (int(x) for x in self.settings.periodo_cierre.split("-"))
        periodo = (anio_cierre, mes_cierre)

        # 1. Separar duplicados internos del Libro de Compras
        registros_activos = self._aislar_duplicados_libro(state)

        # 2. Cruce en dos niveles: exacto (Pasada A) y aproximado por typos (Pasada B)
        comp_disponibles = {c.clave_comprobante: c for c in state.comprobantes}
        libros_pendientes = self._cruzar_exactos(state, registros_activos, comp_disponibles, periodo)
        libros_sin_match = self._cruzar_aproximados(state, libros_pendientes, comp_disponibles)

        # 3. Clasificar registros sin respaldo y comprobantes no cruzados
        self._registrar_solo_en_libro(state, libros_sin_match)
        self._registrar_comprobantes_sobrantes(state, comp_disponibles, periodo)

        # 4. Emitir hallazgos consolidados de diferencias fiscales
        self._emitir_hallazgos_diferencias(state)

        # 5. Preparar casos no-OK para diagnóstico asistido por LLM
        casos_discrepancia = [
            {
                "clave": it.clave,
                "estado": it.estado.value,
                "proveedor": (
                    it.comprobante.razon_social_emisor
                    if it.comprobante
                    else (it.registro_libro.proveedor if it.registro_libro else "")
                ),
                "diferencia_total": str(it.diferencia_total),
                "ajuste_iva": str(it.ajuste_iva),
                "detalles": it.diferencias_detalle,
            }
            for it in state.conciliacion_compras
            if it.estado != EstadoConciliacionCompra.OK
        ]

        conteo_estados = Counter(it.estado.value for it in state.conciliacion_compras)
        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Conciliación de compras: {len(state.conciliacion_compras)} ítems evaluados -> "
                + ", ".join(f"{k}={v}" for k, v in sorted(conteo_estados.items()))
                + "."
            ),
            metricas=dict(conteo_estados),
            requiere_escalamiento=bool(casos_discrepancia),
            casos_ambiguos=casos_discrepancia,
        )

    def resolve_escalated(
        self,
        state: CierreMensualState,
        casos: list[dict[str, Any]],
    ) -> SkillResult:
        if not casos:
            return SkillResult(
                skill_name=self.metadata.name,
                ok=True,
                resumen="Sin discrepancias para diagnosticar.",
            )

        payload_json = json.dumps(casos, ensure_ascii=False, sort_keys=True)
        cache_key = hashlib.sha256(payload_json.encode("utf-8")).hexdigest()[:16]

        diag_map: dict[str, str] = {}
        if self._cache_path.exists():
            try:
                cached = json.loads(self._cache_path.read_text(encoding="utf-8"))
                if cache_key in cached:
                    diag_map = cached[cache_key]
            except Exception:
                diag_map = {}

        origen = "cache"
        if not diag_map and self.llm.enabled:
            origen = "llm"
            prompt = (
                f"{_PROMPT_DIAGNOSTICO_COMPRAS}\n\n"
                f"Discrepancias:\n{json.dumps(casos, ensure_ascii=False, indent=2)}"
            )
            lote = self.llm.extract_structured(prompt, _LoteDiagnosticosCompra)
            if lote is not None:
                diag_map = {d.clave: d.diagnostico for d in lote.diagnosticos}
                self._cache_path.parent.mkdir(parents=True, exist_ok=True)
                self._cache_path.write_text(
                    json.dumps({cache_key: diag_map}, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )

        aplicados = 0
        for item in state.conciliacion_compras:
            if item.clave in diag_map:
                item.explicacion_ia = diag_map[item.clave]
                aplicados += 1
            elif item.estado != EstadoConciliacionCompra.OK and not item.explicacion_ia:
                # Fallback determinista claro si no hay LLM
                item.explicacion_ia = " ".join(item.diferencias_detalle)

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Diagnósticos contables generados ({origen}): "
                f"{aplicados}/{len(casos)} ítems enriquecidos con explicación IA."
            ),
            metricas={"discrepancias": len(casos), "diagnosticos_ia": aplicados, "origen": origen},
        )
