"""Skill 3: Ingesta del extracto bancario (ARS + USD) y retenciones practicadas."""

from __future__ import annotations

import csv
import re
from decimal import Decimal
from pathlib import Path

import openpyxl
from rapidfuzz import fuzz

from conciliacion.models import (
    CategoriaMovimientoBanco,
    CierreMensualState,
    Hallazgo,
    Moneda,
    MovimientoBancario,
    Proveedor,
    Retencion,
    Severidad,
)
from conciliacion.parsing import (
    normalizar_cuit,
    normalizar_pv_numero,
    normalizar_texto,
    normalizar_tipo_comprobante,
    parsear_decimal,
    parsear_fecha,
)
from conciliacion.skills.base import BaseSkill, SkillMetadata, SkillResult


def _clasificar_concepto_ars(concepto: str, es_debito: bool) -> CategoriaMovimientoBanco:
    c = normalizar_texto(concepto)
    if c.startswith("DEVOLUCION TRANSF. RECHAZADA") or "TRANSF. RECHAZADA" in c:
        return CategoriaMovimientoBanco.DEVOLUCION_RECHAZO
    if c.startswith("IMP. LEY 25413") or "SIRCREB" in c:
        return CategoriaMovimientoBanco.IMPUESTO_BANCARIO
    if c.startswith("IVA 21% S/COMISION"):
        return CategoriaMovimientoBanco.IVA_COMISION
    if c.startswith("COMISION "):
        return CategoriaMovimientoBanco.COMISION_BANCARIA
    if c.startswith("AFIP VEP"):
        return CategoriaMovimientoBanco.IMPUESTO_AFIP
    if c.startswith("PAGO HABERES"):
        return CategoriaMovimientoBanco.HABERES
    if c.startswith("DEB. AUTOMATICO") or c.startswith("DEB. AUT."):
        return CategoriaMovimientoBanco.SERVICIO_DEB_AUTO
    if c.startswith("PLAZO FIJO"):
        return CategoriaMovimientoBanco.INVERSION
    if not es_debito and (
        c.startswith("TRANSF RECIBIDA")
        or c.startswith("DEPOSITO EFECTIVO")
        or c.startswith("ACREDITACION LIQ.")
    ):
        return CategoriaMovimientoBanco.COBRANZA_CLIENTE
    if es_debito and (
        c.startswith("TRANSF. ENVIADA A")
        or c.startswith("TRF INMEDIATA CUIT")
        or c.startswith("PAGO PROVEEDORES ")
        or c.startswith("DEB. TRANSF ")
        or c.startswith("CHEQUE CLEARING")
    ):
        return CategoriaMovimientoBanco.PAGO_PROVEEDOR
    return CategoriaMovimientoBanco.OTRO


_ABREVIATURAS: tuple[tuple[str, str], ...] = (
    (r"\bDISTRIB\.?(?=\s|$)", "DISTRIBUIDORA"),
    (r"\bMANT\.?(?=\s|$)", "MANTENIMIENTO"),
    (r"\bSERV\.?(?=\s|$)", "SERVICIOS"),
    (r"\bIND\.?(?=\s|$)", "INDUSTRIAL"),
)


def _expandir_abreviaturas(texto: str) -> str:
    res = normalizar_texto(texto)
    for pat, rep in _ABREVIATURAS:
        res = re.sub(pat, rep, res)
    res = res.replace(".", " ")
    return re.sub(r"\s+", " ", res).strip()


def _resolver_proveedor_por_texto(
    texto_proveedor: str,
    proveedores: dict[str, Proveedor],
) -> tuple[str, str]:
    """Busca un proveedor por nombre potencialmente truncado o abreviado."""
    objetivo = _expandir_abreviaturas(texto_proveedor)
    if not objetivo or len(objetivo) < 4:
        return ("", "")

    mejor_cuit = ""
    mejor_nombre = ""
    mejor_score = 0.0

    for cuit, prov in proveedores.items():
        razon = _expandir_abreviaturas(prov.razon_social)
        # Combinamos prefijo/parcial (útil para nombres truncados a 15-25 chars) y token_set
        score_partial = fuzz.partial_ratio(objetivo, razon)
        score_token = fuzz.token_set_ratio(objetivo, razon)
        palabras_obj = objetivo.split()
        palabras_raz = razon.split()
        coincide_inicio = bool(palabras_obj and palabras_raz and palabras_raz[0].startswith(palabras_obj[0][:5]))
        score = max(score_partial * 0.95, score_token) + (5.0 if coincide_inicio else 0.0)
        if score > mejor_score:
            mejor_score = score
            mejor_cuit = cuit
            mejor_nombre = prov.razon_social

    if mejor_score >= 82.0:
        return (mejor_cuit, mejor_nombre)
    return ("", "")


def _enriquecer_pago_proveedor_ars(
    mov: MovimientoBancario,
    proveedores: dict[str, Proveedor],
    alias_a_cuit: dict[str, str],
) -> None:
    """Extrae CUIT, Alias CBU o nombre truncado del Concepto para identificar al proveedor."""
    c = mov.concepto.strip()
    c_up = normalizar_texto(c)

    # 1. TRF INMEDIATA CUIT 30686750216
    m_cuit = re.search(r"CUIT\s+(\d{11}|\d{2}-\d{8}-\d)", c_up)
    if m_cuit:
        cuit = normalizar_cuit(m_cuit.group(1))
        mov.cuit_detectado = cuit
        if cuit in proveedores:
            mov.proveedor_detectado = proveedores[cuit].razon_social
        return

    # 2. PAGO PROVEEDORES PAPELERA.SUR.MP
    if c_up.startswith("PAGO PROVEEDORES "):
        alias = c_up.removeprefix("PAGO PROVEEDORES ").strip()
        mov.alias_detectado = alias
        if alias in alias_a_cuit:
            cuit = alias_a_cuit[alias]
            mov.cuit_detectado = cuit
            mov.proveedor_detectado = proveedores[cuit].razon_social
        return

    # 3. TRANSF. ENVIADA A <NOMBRE TRUNCADO>
    if c_up.startswith("TRANSF. ENVIADA A "):
        nombre_raw = c_up.removeprefix("TRANSF. ENVIADA A ").strip()
        cuit, razon = _resolver_proveedor_por_texto(nombre_raw, proveedores)
        mov.cuit_detectado = cuit
        mov.proveedor_detectado = razon or nombre_raw
        return

    # 4. DEB. TRANSF <NOMBRE TRUNCADO> OP-XXXX
    if c_up.startswith("DEB. TRANSF "):
        resto = c_up.removeprefix("DEB. TRANSF ").strip()
        nombre_raw = re.sub(r"\s+OP-\d+\s*$", "", resto).strip()
        cuit, razon = _resolver_proveedor_por_texto(nombre_raw, proveedores)
        mov.cuit_detectado = cuit
        mov.proveedor_detectado = razon or nombre_raw
        return

    # 5. CHEQUE CLEARING N° XXXXXXXX -> sin beneficiario en el extracto
    if c_up.startswith("CHEQUE CLEARING"):
        return


class BancoRetencionesSkill(BaseSkill):
    metadata = SkillMetadata(
        name="banco_retenciones",
        description=(
            "Parsea extracto_bancario.xlsx (Cuenta Corriente ARS y Caja de Ahorro USD) "
            "y retenciones_practicadas.csv, clasificando movimientos y anulando rechazos."
        ),
        fase="ingesta",
        uses_llm=False,
        depends_on=["libro_compras"],
    )

    def run(self, state: CierreMensualState) -> SkillResult:
        banco_path = self.settings.extracto_bancario_path
        ret_path = self.settings.retenciones_path
        errores: list[str] = []
        if not banco_path.exists():
            errores.append(f"No se encontró {banco_path}")
        if not ret_path.exists():
            errores.append(f"No se encontró {ret_path}")
        if errores:
            return SkillResult(
                skill_name=self.metadata.name,
                ok=False,
                resumen="Faltan archivos de banco o retenciones.",
                errores=errores,
            )

        alias_a_cuit = {
            prov.alias_cbu.upper(): cuit
            for cuit, prov in state.proveedores.items()
            if prov.alias_cbu
        }

        wb = openpyxl.load_workbook(banco_path, data_only=True)
        try:
            stats_ars = self._cargar_cuenta_ars(wb, state, alias_a_cuit)
            stats_usd = self._cargar_cuenta_usd(wb, state)
        finally:
            wb.close()

        rechazos_vinculados = self._vincular_devoluciones_rechazo(state)
        self._cargar_retenciones(ret_path, state)

        pagos_prov = sum(
            1
            for m in state.movimientos_banco
            if m.categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR and not m.anulado_por_rechazo
        )

        return SkillResult(
            skill_name=self.metadata.name,
            ok=True,
            resumen=(
                f"Banco y retenciones normalizados: {stats_ars['movimientos']} mov. ARS "
                f"({stats_ars['continuaciones']} líneas unidas, {stats_ars['cortes']} cortes de página), "
                f"{stats_usd['movimientos']} mov. USD, {pagos_prov} pagos efectivos a proveedores, "
                f"{rechazos_vinculados} rechazo(s) anulado(s), {len(state.retenciones)} retenciones."
            ),
            metricas={
                "movimientos_ars": stats_ars["movimientos"],
                "movimientos_usd": stats_usd["movimientos"],
                "continuaciones_unidas": stats_ars["continuaciones"],
                "cortes_pagina_filtrados": stats_ars["cortes"],
                "pagos_proveedores_efectivos": pagos_prov,
                "rechazos_anulados": rechazos_vinculados,
                "retenciones": len(state.retenciones),
            },
        )

    def _cargar_cuenta_ars(
        self,
        wb: openpyxl.Workbook,
        state: CierreMensualState,
        alias_a_cuit: dict[str, str],
    ) -> dict[str, int]:
        ws = wb["Cuenta Corriente ARS"]
        saldo_esperado = Decimal("0.00")
        tiene_saldo_inicial = False
        continuaciones = 0
        cortes = 0
        descuadres_saldo = 0
        movimientos_ars: list[MovimientoBancario] = []

        for r in range(8, ws.max_row + 1):
            a = ws.cell(r, 1).value
            b = ws.cell(r, 2).value
            c = ws.cell(r, 3).value
            d = ws.cell(r, 4).value
            e = ws.cell(r, 5).value
            f = ws.cell(r, 6).value
            g = ws.cell(r, 7).value
            h = ws.cell(r, 8).value

            # Encabezados (fila 8 y encabezados repetidos tras saltos de página)
            if isinstance(a, str) and normalizar_texto(a) == "FECHA":
                if r > 8:
                    cortes += 1
                continue

            # Saldo anterior / Saldo transportado
            c_txt = str(c or "")
            c_up = normalizar_texto(c_txt)
            if a is None and c_up == "SALDO ANTERIOR":
                saldo_esperado = parsear_decimal(h)
                tiene_saldo_inicial = True
                continue
            if a is None and c_up == "SALDO TRANSPORTADO":
                cortes += 1
                continue

            # Fila de continuación de texto (Concepto cortado a 34 chars)
            if a is None and b is None and c_txt and h is None and movimientos_ars:
                movimientos_ars[-1].concepto += c_txt
                continuaciones += 1
                continue

            if a is None:
                continue

            fecha, _ = parsear_fecha(a)
            fecha_valor, _ = parsear_fecha(b)
            if fecha is None:
                continue

            debito = parsear_decimal(f)
            credito = parsear_decimal(g)
            saldo = parsear_decimal(h)

            if tiene_saldo_inicial:
                saldo_esperado = (saldo_esperado - debito + credito).quantize(Decimal("0.01"))
                if abs(saldo_esperado - saldo) > Decimal("0.01"):
                    descuadres_saldo += 1
                    saldo_esperado = saldo

            es_debito = debito > Decimal("0.00")
            categoria = _clasificar_concepto_ars(c_txt, es_debito=es_debito)

            mov = MovimientoBancario(
                cuenta="CC_ARS",
                fila_excel=r,
                fecha=fecha,
                fecha_valor=fecha_valor,
                concepto=c_txt.strip(),
                referencia=str(d or "").strip(),
                nro_operacion=str(int(e)) if isinstance(e, (int, float)) else str(e or "").strip(),
                moneda=Moneda.ARS,
                debito=debito,
                credito=credito,
                saldo=saldo,
                categoria=categoria,
            )
            if categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR:
                _enriquecer_pago_proveedor_ars(mov, state.proveedores, alias_a_cuit)
                if fecha_valor and fecha_valor != fecha:
                    state.hallazgos.append(
                        Hallazgo(
                            origen_skill=self.metadata.name,
                            severidad=Severidad.INFO,
                            categoria="CLEARING_DIFERENCIA_FECHA_VALOR",
                            descripcion=(
                                f"Movimiento '{mov.concepto}' (OP {mov.nro_operacion}) debitado el "
                                f"{fecha.strftime('%d/%m/%Y')} con fecha valor {fecha_valor.strftime('%d/%m/%Y')}."
                            ),
                            referencia=f"Banco ARS fila {r}",
                            monto_impacto=debito,
                        )
                    )

            movimientos_ars.append(mov)

        if descuadres_saldo > 0:
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.CRITICA,
                    categoria="DESCUADRE_SALDO_BANCO",
                    descripcion=f"Se detectaron {descuadres_saldo} descuadre(s) de saldo acumulado en CC ARS.",
                    referencia="extracto_bancario.xlsx / Cuenta Corriente ARS",
                )
            )

        state.movimientos_banco.extend(movimientos_ars)
        return {
            "movimientos": len(movimientos_ars),
            "continuaciones": continuaciones,
            "cortes": cortes,
        }

    def _cargar_cuenta_usd(
        self,
        wb: openpyxl.Workbook,
        state: CierreMensualState,
    ) -> dict[str, int]:
        ws = wb["Caja de Ahorro USD"]
        saldo_esperado = Decimal("0.00")
        tiene_saldo_inicial = False
        descuadres = 0
        movimientos_usd: list[MovimientoBancario] = []

        for r in range(4, ws.max_row + 1):
            a = ws.cell(r, 1).value
            b = ws.cell(r, 2).value
            c = ws.cell(r, 3).value
            d = ws.cell(r, 4).value

            desc = str(b or "").strip()
            desc_up = normalizar_texto(desc)
            if a is None and "SALDO INICIAL" in desc_up:
                saldo_esperado = parsear_decimal(d)
                tiene_saldo_inicial = True
                continue
            if a is None:
                continue

            fecha, _ = parsear_fecha(a)
            if fecha is None:
                continue

            importe = parsear_decimal(c)
            saldo = parsear_decimal(d)
            debito = abs(importe) if importe < Decimal("0.00") else Decimal("0.00")
            credito = importe if importe > Decimal("0.00") else Decimal("0.00")

            if tiene_saldo_inicial:
                saldo_esperado = (saldo_esperado - debito + credito).quantize(Decimal("0.01"))
                if abs(saldo_esperado - saldo) > Decimal("0.01"):
                    descuadres += 1
                    saldo_esperado = saldo

            if desc_up.startswith("COMISION"):
                categoria = CategoriaMovimientoBanco.COMISION_BANCARIA
            elif desc_up.startswith("TRANSF RECIBIDA"):
                categoria = CategoriaMovimientoBanco.COBRANZA_CLIENTE
            elif debito > Decimal("0.00") and "TRANSF" in desc_up:
                categoria = CategoriaMovimientoBanco.PAGO_PROVEEDOR
            else:
                categoria = CategoriaMovimientoBanco.OTRO

            cuit_det = ""
            prov_det = ""
            if categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR:
                nombre_raw = re.sub(r"^TRANSF\.?\s*(EXTERIOR/LOCAL)?\s*USD\s*", "", desc_up).strip()
                cuit_det, prov_det = _resolver_proveedor_por_texto(nombre_raw, state.proveedores)
                prov_det = prov_det or nombre_raw

            movimientos_usd.append(
                MovimientoBancario(
                    cuenta="CA_USD",
                    fila_excel=r,
                    fecha=fecha,
                    fecha_valor=fecha,
                    concepto=desc,
                    nro_operacion=f"USD-{r}",
                    moneda=Moneda.USD,
                    debito=debito,
                    credito=credito,
                    saldo=saldo,
                    categoria=categoria,
                    cuit_detectado=cuit_det,
                    proveedor_detectado=prov_det,
                )
            )

        if descuadres > 0:
            state.hallazgos.append(
                Hallazgo(
                    origen_skill=self.metadata.name,
                    severidad=Severidad.CRITICA,
                    categoria="DESCUADRE_SALDO_BANCO_USD",
                    descripcion=f"Se detectaron {descuadres} descuadre(s) de saldo acumulado en CA USD.",
                    referencia="extracto_bancario.xlsx / Caja de Ahorro USD",
                )
            )

        state.movimientos_banco.extend(movimientos_usd)
        return {"movimientos": len(movimientos_usd)}

    def _vincular_devoluciones_rechazo(self, state: CierreMensualState) -> int:
        por_op = {m.nro_operacion: m for m in state.movimientos_banco if m.nro_operacion}
        vinculados = 0
        for mov in state.movimientos_banco:
            if mov.categoria != CategoriaMovimientoBanco.DEVOLUCION_RECHAZO:
                continue
            m_op = re.search(r"OP\s+(\d+)", normalizar_texto(mov.concepto))
            if not m_op:
                continue
            op_orig = m_op.group(1)
            orig = por_op.get(op_orig)
            if orig and orig.debito == mov.credito:
                orig.anulado_por_rechazo = True
                orig.nro_operacion_vinculada = mov.nro_operacion
                mov.anulado_por_rechazo = True
                mov.nro_operacion_vinculada = orig.nro_operacion
                vinculados += 1
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.ADVERTENCIA,
                        categoria="TRANSFERENCIA_RECHAZADA",
                        descripcion=(
                            f"Transferencia '{orig.concepto}' ({orig.fecha.strftime('%d/%m/%Y')}, "
                            f"OP {orig.nro_operacion}) por ARS {orig.debito:,.2f} fue rechazada y "
                            f"devuelta el {mov.fecha.strftime('%d/%m/%Y')} (OP {mov.nro_operacion}). "
                            "Se excluye como pago efectivo."
                        ),
                        referencia=f"OP {orig.nro_operacion} / OP {mov.nro_operacion}",
                        monto_impacto=orig.debito,
                        accion_sugerida="Confirmar nuevo CBU con el proveedor y reprogramar el pago.",
                    )
                )
        return vinculados

    def _cargar_retenciones(self, path: Path, state: CierreMensualState) -> None:
        raw_bytes = path.read_bytes()
        try:
            contenido = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            contenido = raw_bytes.decode("cp1252")

        reader = csv.DictReader(contenido.splitlines(), delimiter=";")
        for idx, row in enumerate(reader, start=2):
            # Normalizar nombres de columnas (por tildes/espacios)
            norm_row = {normalizar_texto(k): (v or "").strip() for k, v in row.items() if k}
            fecha, _ = parsear_fecha(norm_row.get("FECHA", ""))
            if fecha is None:
                continue
            cuit = normalizar_cuit(norm_row.get("CUIT RETENIDO", ""))
            cbtes_raw = norm_row.get("COMPROBANTES", "")
            cbtes_norm: list[str] = []
            if cbtes_raw:
                for token in re.split(r"[,;/]+", cbtes_raw):
                    token = token.strip()
                    if not token:
                        continue
                    tipo = normalizar_tipo_comprobante(token)
                    pv, num = normalizar_pv_numero(token)
                    if pv and num:
                        cbtes_norm.append(f"{tipo.value} {pv}-{num}")
                    else:
                        cbtes_norm.append(token)
            else:
                state.hallazgos.append(
                    Hallazgo(
                        origen_skill=self.metadata.name,
                        severidad=Severidad.ADVERTENCIA,
                        categoria="RETENCION_SIN_COMPROBANTE",
                        descripcion=(
                            f"Retención {norm_row.get('IMPUESTO', '')} cert. "
                            f"{norm_row.get('NRO CERTIFICADO', '')} a {norm_row.get('RAZON SOCIAL', '')} "
                            f"({fecha.strftime('%d/%m/%Y')}) no especifica comprobante asociado."
                        ),
                        referencia=f"retenciones_practicadas.csv fila {idx}",
                        monto_impacto=parsear_decimal(norm_row.get("IMPORTE RETENIDO", "0")),
                        accion_sugerida="Imputar por base imponible / fecha en conciliación de pagos.",
                    )
                )

            state.retenciones.append(
                Retencion(
                    fecha=fecha,
                    nro_certificado=norm_row.get("NRO CERTIFICADO", ""),
                    cuit_retenido=cuit,
                    razon_social=norm_row.get("RAZON SOCIAL", ""),
                    impuesto=norm_row.get("IMPUESTO", ""),
                    base_imponible=parsear_decimal(norm_row.get("BASE IMPONIBLE", "0")),
                    alicuota=parsear_decimal(norm_row.get("ALICUOTA", "0")),
                    importe_retenido=parsear_decimal(norm_row.get("IMPORTE RETENIDO", "0")),
                    comprobantes=cbtes_norm,
                )
            )
