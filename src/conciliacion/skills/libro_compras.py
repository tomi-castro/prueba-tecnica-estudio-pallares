"""Skill 2: Ingesta y normalización de libro_compras.xlsx (4 hojas)."""

from __future__ import annotations

from decimal import Decimal
from typing import Any

import openpyxl
from rapidfuzz import fuzz

from conciliacion.models import (
    CierreMensualState,
    Cotizacion,
    Hallazgo,
    PendienteOctubre,
    Proveedor,
    RegistroLibro,
    Severidad,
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


def _es_fila_subtotal(valores: list[Any]) -> bool:
    texto_fila = " ".join(normalizar_texto(v) for v in valores if isinstance(v, str))
    return "SUBTOTAL" in texto_fila or texto_fila.startswith("TOTAL ") or "TOTAL NOVIEMBRE" in texto_fila


def _buscar_cuit_por_nombre(nombre: str, proveedores: dict[str, Proveedor]) -> str:
    """Busca el CUIT de un proveedor por similitud de razón social."""
    objetivo = normalizar_texto(nombre)
    if not objetivo:
        return ""
    mejor_cuit = ""
    mejor_score = 0.0
    for cuit, prov in proveedores.items():
        score = fuzz.token_set_ratio(objetivo, normalizar_texto(prov.razon_social))
        if score > mejor_score:
            mejor_score = score
            mejor_cuit = cuit
    return mejor_cuit if mejor_score >= 80.0 else ""


class LibroComprasSkill(BaseSkill):
    metadata = SkillMetadata(
        name="libro_compras",
        description=(
            "Parsea y limpia libro_compras.xlsx: Noviembre, Pendientes Octubre, "
            "Cotizaciones USD BNA y padrón de Proveedores."
        ),
        fase="ingesta",
        uses_llm=False,
        depends_on=[],
    )

    def run(self, state: CierreMensualState) -> SkillResult:
        path = self.settings.libro_compras_path
        if not path.exists():
            return SkillResult(
                skill_name=self.metadata.name,
                ok=False,
                resumen=f"No se encontró {path}.",
                errores=[f"Archivo inexistente: {path}"],
            )

        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            self._cargar_proveedores(wb, state)
            self._cargar_cotizaciones(wb, state)
            self._cargar_pendientes_octubre(wb, state)
            subtotales_omitidos = self._cargar_noviembre(wb, state)
        finally:
            wb.close()

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Libro normalizado: {len(state.libro_compras)} registros en Noviembre "
                f"({subtotales_omitidos} subtotales omitidos), "
                f"{len(state.pendientes_octubre)} pendientes de octubre, "
                f"{len(state.cotizaciones)} cotizaciones y {len(state.proveedores)} proveedores."
            ),
            metricas={
                "registros_libro": len(state.libro_compras),
                "subtotales_omitidos": subtotales_omitidos,
                "pendientes_octubre": len(state.pendientes_octubre),
                "cotizaciones": len(state.cotizaciones),
                "proveedores": len(state.proveedores),
            },
        )

    def _cargar_proveedores(self, wb: openpyxl.Workbook, state: CierreMensualState) -> None:
        ws = wb["Proveedores"]
        for r in range(2, ws.max_row + 1):
            cuit_raw = ws.cell(r, 1).value
            razon = ws.cell(r, 2).value
            if not cuit_raw and not razon:
                continue
            cuit = normalizar_cuit(cuit_raw)
            if not cuit:
                continue
            state.proveedores[cuit] = Proveedor(
                cuit=cuit,
                razon_social=str(razon or "").strip(),
                condicion_iva=str(ws.cell(r, 3).value or "").strip(),
                moneda_habitual=normalizar_moneda(ws.cell(r, 4).value),
                alias_cbu=str(ws.cell(r, 5).value or "").strip().upper(),
            )

    def _cargar_cotizaciones(self, wb: openpyxl.Workbook, state: CierreMensualState) -> None:
        ws = wb["Cotizaciones"]
        for r in range(4, ws.max_row + 1):
            fecha_raw = ws.cell(r, 1).value
            comp_raw = ws.cell(r, 2).value
            vend_raw = ws.cell(r, 3).value
            if fecha_raw is None:
                continue
            fecha, _ = parsear_fecha(fecha_raw)
            if fecha is None:
                continue
            state.cotizaciones.append(
                Cotizacion(
                    fecha=fecha,
                    comprador=parsear_decimal(comp_raw),
                    vendedor=parsear_decimal(vend_raw),
                )
            )

    def _cargar_pendientes_octubre(self, wb: openpyxl.Workbook, state: CierreMensualState) -> None:
        ws = wb["Pendientes Octubre"]
        for r in range(4, ws.max_row + 1):
            fecha_raw = ws.cell(r, 1).value
            nro_raw = ws.cell(r, 3).value
            if fecha_raw is None and nro_raw is None:
                continue
            fecha, _ = parsear_fecha(fecha_raw)
            if fecha is None:
                continue
            pv, num = normalizar_pv_numero(str(nro_raw or ""))
            cuit = normalizar_cuit(ws.cell(r, 4).value)
            total = parsear_decimal(ws.cell(r, 6).value)
            pagado = parsear_decimal(ws.cell(r, 7).value)
            saldo_raw = ws.cell(r, 8).value
            # Columna H contiene fórmula (=F-G) sin caché en openpyxl; calculamos si viene vacía
            saldo = (
                parsear_decimal(saldo_raw)
                if saldo_raw is not None
                else (total - pagado).quantize(Decimal("0.01"))
            )
            state.pendientes_octubre.append(
                PendienteOctubre(
                    fila_excel=r,
                    fecha=fecha,
                    tipo=normalizar_tipo_comprobante(ws.cell(r, 2).value),
                    punto_venta=pv,
                    numero=num,
                    cuit=cuit,
                    proveedor=str(ws.cell(r, 5).value or "").strip(),
                    total=total,
                    pagado_a_cuenta=pagado,
                    saldo_pendiente=saldo,
                )
            )

    def _cargar_noviembre(self, wb: openpyxl.Workbook, state: CierreMensualState) -> int:
        ws = wb["Noviembre"]
        subtotales_omitidos = 0
        anio, mes = (int(x) for x in self.settings.periodo_cierre.split("-"))

        for r in range(6, ws.max_row + 1):
            fila = [ws.cell(r, c).value for c in range(1, 13)]
            if all(v is None or str(v).strip() == "" for v in fila):
                continue
            if _es_fila_subtotal(fila):
                subtotales_omitidos += 1
                continue

            fecha_raw = fila[0]
            tipo_raw = fila[1]
            nro_raw = fila[2]
            cuit_raw = fila[3]
            proveedor_raw = str(fila[4] or "").strip()
            neto = parsear_decimal(fila[5])
            no_gravado = parsear_decimal(fila[6])
            iva = parsear_decimal(fila[7])
            percepciones = parsear_decimal(fila[8])
            total = parsear_decimal(fila[9])
            moneda = normalizar_moneda(fila[10])
            obs = str(fila[11] or "").strip()

            fecha, avisos_fecha = parsear_fecha(fecha_raw, mes_esperado=mes, anio_esperado=anio)
            for aviso in avisos_fecha:
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.ADVERTENCIA,
                        categoria="FECHA_FORMATO_AMBIGUO",
                        descripcion=f"Fila {r} del Libro de Compras ({proveedor_raw}): {aviso}",
                        referencia=f"Libro fila {r}",
                        accion_sugerida="Verificar fecha contra comprobante original.",
                    )
                )

            pv, num = normalizar_pv_numero(str(nro_raw or ""))
            tipo = normalizar_tipo_comprobante(tipo_raw)
            cuit = normalizar_cuit(cuit_raw)

            if not cuit and proveedor_raw:
                cuit_inferido = _buscar_cuit_por_nombre(proveedor_raw, state.proveedores)
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.ADVERTENCIA,
                        categoria="CUIT_FALTANTE_LIBRO",
                        descripcion=(
                            f"Fila {r} ({proveedor_raw}, {tipo.value} {pv}-{num}) sin CUIT en el Libro. "
                            + (
                                f"Completado desde padrón de Proveedores: {cuit_inferido}."
                                if cuit_inferido
                                else "No se pudo inferir desde el padrón."
                            )
                        ),
                        referencia=f"Libro fila {r}",
                        accion_sugerida="Completar CUIT en el Libro IVA Compras.",
                    )
                )
                cuit = cuit_inferido
            elif cuit and cuit not in state.proveedores:
                # Verifica si difiere del padrón de proveedores por posible error de tipeo
                cuit_padron = _buscar_cuit_por_nombre(proveedor_raw, state.proveedores)
                detalle_padron = (
                    f" En el padrón de Proveedores figura {cuit_padron}."
                    if cuit_padron and cuit_padron != cuit
                    else ""
                )
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.CRITICA,
                        categoria="CUIT_NO_EN_PADRON",
                        descripcion=(
                            f"Fila {r} ({proveedor_raw}, {tipo.value} {pv}-{num}): "
                            f"CUIT {cuit} no figura en el padrón de Proveedores.{detalle_padron}"
                        ),
                        referencia=f"Libro fila {r}",
                        accion_sugerida="Verificar posible error de tipeo en el CUIT antes de presentar Libro IVA Digital.",
                    )
                )

            # Control aritmético interno de la fila del libro
            suma_componentes = (neto + no_gravado + iva + percepciones).quantize(Decimal("0.01"))
            dif_fila = (total - suma_componentes).quantize(Decimal("0.01"))
            if abs(dif_fila) > Decimal("0.05"):
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.CRITICA,
                        categoria="ERROR_SUMA_LIBRO",
                        descripcion=(
                            f"Fila {r} ({proveedor_raw}, {tipo.value} {pv}-{num}): "
                            f"Neto + NoGravado + IVA + Percepciones = {suma_componentes:,.2f} "
                            f"difiere del Total registrado {total:,.2f} (dif. {dif_fila:,.2f})."
                        ),
                        referencia=f"Libro fila {r}",
                        monto_impacto=dif_fila,
                        accion_sugerida="Revisar importes de la fila contra la factura original.",
                    )
                )

            state.libro_compras.append(
                RegistroLibro(
                    fila_excel=r,
                    fecha=fecha,
                    fecha_raw=str(fecha_raw or ""),
                    tipo=tipo,
                    punto_venta=pv,
                    numero=num,
                    cuit=cuit,
                    proveedor=proveedor_raw,
                    neto_gravado=neto,
                    no_gravado_exento=no_gravado,
                    iva=iva,
                    percepciones=percepciones,
                    total=total,
                    moneda=moneda,
                    observaciones=obs,
                )
            )

        return subtotales_omitidos
