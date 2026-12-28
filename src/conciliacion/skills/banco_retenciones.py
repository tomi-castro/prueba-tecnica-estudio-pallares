"""Skill 3: Ingesta del extracto bancario (ARS + USD) y retenciones practicadas."""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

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

_TOLERANCIA_SALDO = Decimal("0.01")
_UMBRAL_SCORE_PROVEEDOR = 82.0

_PREFIJOS_COBRANZA_ARS = (
    "TRANSF RECIBIDA",
    "DEPOSITO EFECTIVO",
    "ACREDITACION LIQ.",
)
_PREFIJOS_PAGO_PROVEEDOR_ARS = (
    "TRANSF. ENVIADA A",
    "TRF INMEDIATA CUIT",
    "PAGO PROVEEDORES ",
    "DEB. TRANSF ",
    "CHEQUE CLEARING",
)
_ABREVIATURAS: tuple[tuple[str, str], ...] = (
    (r"\bDISTRIB\.?(?=\s|$)", "DISTRIBUIDORA"),
    (r"\bMANT\.?(?=\s|$)", "MANTENIMIENTO"),
    (r"\bSERV\.?(?=\s|$)", "SERVICIOS"),
    (r"\bIND\.?(?=\s|$)", "INDUSTRIAL"),
)


# ===========================================================================
# 1. Clasificación de movimientos bancarios (ARS y USD)
# ===========================================================================


def _clasificar_concepto_ars(concepto: str, *, es_debito: bool) -> CategoriaMovimientoBanco:
    """Asigna la categoría contable de un movimiento de Cuenta Corriente ARS."""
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
    if c.startswith(("DEB. AUTOMATICO", "DEB. AUT.")):
        return CategoriaMovimientoBanco.SERVICIO_DEB_AUTO
    if c.startswith("PLAZO FIJO"):
        return CategoriaMovimientoBanco.INVERSION
    if not es_debito and c.startswith(_PREFIJOS_COBRANZA_ARS):
        return CategoriaMovimientoBanco.COBRANZA_CLIENTE
    if es_debito and c.startswith(_PREFIJOS_PAGO_PROVEEDOR_ARS):
        return CategoriaMovimientoBanco.PAGO_PROVEEDOR
    return CategoriaMovimientoBanco.OTRO


def _clasificar_concepto_usd(concepto: str, *, es_debito: bool) -> CategoriaMovimientoBanco:
    """Asigna la categoría contable de un movimiento de Caja de Ahorro USD."""
    c = normalizar_texto(concepto)
    if c.startswith("COMISION"):
        return CategoriaMovimientoBanco.COMISION_BANCARIA
    if c.startswith("TRANSF RECIBIDA"):
        return CategoriaMovimientoBanco.COBRANZA_CLIENTE
    if es_debito and "TRANSF" in c:
        return CategoriaMovimientoBanco.PAGO_PROVEEDOR
    return CategoriaMovimientoBanco.OTRO


# ===========================================================================
# 2. Resolución y enriquecimiento de proveedores en egresos bancarios
# ===========================================================================


def _construir_indice_alias(proveedores: dict[str, Proveedor]) -> dict[str, str]:
    """Indexa `ALIAS_CBU -> CUIT` en mayúsculas a partir del padrón de proveedores."""
    return {
        prov.alias_cbu.upper(): cuit
        for cuit, prov in proveedores.items()
        if prov.alias_cbu
    }


def _expandir_abreviaturas(texto: str) -> str:
    res = normalizar_texto(texto)
    for patron, reemplazo in _ABREVIATURAS:
        res = re.sub(patron, reemplazo, res)
    res = res.replace(".", " ")
    return re.sub(r"\s+", " ", res).strip()


def _resolver_proveedor_por_texto(
    texto_proveedor: str,
    proveedores: dict[str, Proveedor],
) -> tuple[str, str]:
    """Busca un proveedor por nombre potencialmente truncado o abreviado."""
    objetivo = _expandir_abreviaturas(texto_proveedor)
    if len(objetivo) < 4:
        return ("", "")

    mejor_cuit = ""
    mejor_nombre = ""
    mejor_score = 0.0
    palabras_obj = objetivo.split()

    for cuit, prov in proveedores.items():
        razon = _expandir_abreviaturas(prov.razon_social)
        # Combinamos partial_ratio (útil para nombres truncados a 15-25 chars) y token_set_ratio
        score_partial = fuzz.partial_ratio(objetivo, razon)
        score_token = fuzz.token_set_ratio(objetivo, razon)
        palabras_raz = razon.split()
        coincide_inicio = bool(
            palabras_obj and palabras_raz and palabras_raz[0].startswith(palabras_obj[0][:5])
        )
        score = max(score_partial * 0.95, score_token) + (5.0 if coincide_inicio else 0.0)
        if score > mejor_score:
            mejor_score = score
            mejor_cuit = cuit
            mejor_nombre = prov.razon_social

    if mejor_score >= _UMBRAL_SCORE_PROVEEDOR:
        return (mejor_cuit, mejor_nombre)
    return ("", "")


def _enriquecer_pago_proveedor_ars(
    mov: MovimientoBancario,
    proveedores: dict[str, Proveedor],
    alias_a_cuit: dict[str, str],
) -> None:
    """Identifica al proveedor en un pago ARS (por CUIT, Alias CBU o nombre truncado)."""
    c_up = normalizar_texto(mov.concepto)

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


def _enriquecer_pago_proveedor_usd(
    mov: MovimientoBancario,
    proveedores: dict[str, Proveedor],
) -> None:
    """Identifica al proveedor en una transferencia saliente en USD."""
    desc_up = normalizar_texto(mov.concepto)
    nombre_raw = re.sub(r"^TRANSF\.?\s*(EXTERIOR/LOCAL)?\s*USD\s*", "", desc_up).strip()
    cuit, razon = _resolver_proveedor_por_texto(nombre_raw, proveedores)
    mov.cuit_detectado = cuit
    mov.proveedor_detectado = razon or nombre_raw


# ===========================================================================
# 3. Utilidades puras de control de saldo y parseo de retenciones
# ===========================================================================


@dataclass
class _ControlSaldo:
    """Verifica movimiento a movimiento que saldo_anterior - débito + crédito == saldo."""

    saldo_esperado: Decimal = Decimal("0.00")
    inicializado: bool = False
    descuadres: int = 0

    def fijar_saldo_inicial(self, saldo: Decimal) -> None:
        self.saldo_esperado = saldo
        self.inicializado = True

    def verificar(self, debito: Decimal, credito: Decimal, saldo_informado: Decimal) -> None:
        if not self.inicializado:
            return
        esperado = (self.saldo_esperado - debito + credito).quantize(Decimal("0.01"))
        if abs(esperado - saldo_informado) > _TOLERANCIA_SALDO:
            self.descuadres += 1
            self.saldo_esperado = saldo_informado
        else:
            self.saldo_esperado = esperado


def _normalizar_nro_operacion(valor: Any) -> str:
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return str(int(valor))
    return str(valor or "").strip()


def _leer_texto_csv(path: Path) -> str:
    raw_bytes = path.read_bytes()
    try:
        return raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw_bytes.decode("cp1252")


def _parsear_comprobantes_retencion(raw: str) -> list[str]:
    """Normaliza la lista de comprobantes asociados a una retención (ej. 'FA 0001-00013556')."""
    resultado: list[str] = []
    for token in re.split(r"[,;/]+", raw):
        token = token.strip()
        if not token:
            continue
        tipo = normalizar_tipo_comprobante(token)
        pv, num = normalizar_pv_numero(token)
        resultado.append(f"{tipo.value} {pv}-{num}" if (pv and num) else token)
    return resultado


# ===========================================================================
# 4. Skill principal
# ===========================================================================


@dataclass
class _StatsCuentaARS:
    movimientos: int = 0
    continuaciones: int = 0
    cortes: int = 0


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

    def _construir_movimiento_ars(
        self,
        fila: int,
        valores: tuple[Any, ...],
        control_saldo: _ControlSaldo,
        state: CierreMensualState,
        alias_a_cuit: dict[str, str],
    ) -> MovimientoBancario | None:
        a, b, c, d, e, f, g, h = valores
        fecha, _ = parsear_fecha(a)
        if fecha is None:
            return None

        fecha_valor, _ = parsear_fecha(b)
        debito = parsear_decimal(f)
        credito = parsear_decimal(g)
        saldo = parsear_decimal(h)
        control_saldo.verificar(debito, credito, saldo)

        concepto_raw = str(c or "")
        categoria = _clasificar_concepto_ars(concepto_raw, es_debito=debito > Decimal("0.00"))
        mov = MovimientoBancario(
            cuenta="CC_ARS",
            fila_excel=fila,
            fecha=fecha,
            fecha_valor=fecha_valor,
            concepto=concepto_raw.strip(),
            referencia=str(d or "").strip(),
            nro_operacion=_normalizar_nro_operacion(e),
            moneda=Moneda.ARS,
            debito=debito,
            credito=credito,
            saldo=saldo,
            categoria=categoria,
        )

        if categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR:
            _enriquecer_pago_proveedor_ars(mov, state.proveedores, alias_a_cuit)
            if fecha_valor and fecha_valor != fecha:
                self._registrar_hallazgo(
                    state,
                    Severidad.INFO,
                    "CLEARING_DIFERENCIA_FECHA_VALOR",
                    (
                        f"Movimiento '{mov.concepto}' (OP {mov.nro_operacion}) debitado el "
                        f"{fecha.strftime('%d/%m/%Y')} con fecha valor {fecha_valor.strftime('%d/%m/%Y')}."
                    ),
                    referencia=f"Banco ARS fila {fila}",
                    monto=debito,
                )

        return mov

    def _cargar_cuenta_ars(
        self,
        wb: openpyxl.Workbook,
        state: CierreMensualState,
        alias_a_cuit: dict[str, str],
    ) -> _StatsCuentaARS:
        ws = wb["Cuenta Corriente ARS"]
        control_saldo = _ControlSaldo()
        stats = _StatsCuentaARS()
        movimientos_ars: list[MovimientoBancario] = []

        for fila, valores in enumerate(ws.iter_rows(min_row=8, max_col=8, values_only=True), start=8):
            a, b, c, _, _, _, _, h = valores

            # Encabezados (fila 8 y encabezados repetidos tras saltos de página)
            if isinstance(a, str) and normalizar_texto(a) == "FECHA":
                if fila > 8:
                    stats.cortes += 1
                continue

            c_txt = str(c or "")
            c_up = normalizar_texto(c_txt)

            # Saldo anterior / Saldo transportado
            if a is None and c_up == "SALDO ANTERIOR":
                control_saldo.fijar_saldo_inicial(parsear_decimal(h))
                continue
            if a is None and c_up == "SALDO TRANSPORTADO":
                stats.cortes += 1
                continue

            # Fila de continuación de texto (Concepto cortado a 34 chars)
            if a is None and b is None and c_txt and h is None and movimientos_ars:
                movimientos_ars[-1].concepto += c_txt
                stats.continuaciones += 1
                continue

            if a is None:
                continue

            mov = self._construir_movimiento_ars(fila, valores, control_saldo, state, alias_a_cuit)
            if mov is not None:
                movimientos_ars.append(mov)

        if control_saldo.descuadres > 0:
            self._registrar_hallazgo(
                state,
                Severidad.CRITICA,
                "DESCUADRE_SALDO_BANCO",
                f"Se detectaron {control_saldo.descuadres} descuadre(s) de saldo acumulado en CC ARS.",
                referencia="extracto_bancario.xlsx / Cuenta Corriente ARS",
            )

        state.movimientos_banco.extend(movimientos_ars)
        stats.movimientos = len(movimientos_ars)
        return stats

    def _construir_movimiento_usd(
        self,
        fila: int,
        valores: tuple[Any, ...],
        control_saldo: _ControlSaldo,
        state: CierreMensualState,
    ) -> MovimientoBancario | None:
        a, b, c, d = valores
        fecha, _ = parsear_fecha(a)
        if fecha is None:
            return None

        desc = str(b or "").strip()
        importe = parsear_decimal(c)
        saldo = parsear_decimal(d)
        debito = abs(importe) if importe < Decimal("0.00") else Decimal("0.00")
        credito = importe if importe > Decimal("0.00") else Decimal("0.00")
        control_saldo.verificar(debito, credito, saldo)

        categoria = _clasificar_concepto_usd(desc, es_debito=debito > Decimal("0.00"))
        mov = MovimientoBancario(
            cuenta="CA_USD",
            fila_excel=fila,
            fecha=fecha,
            fecha_valor=fecha,
            concepto=desc,
            nro_operacion=f"USD-{fila}",
            moneda=Moneda.USD,
            debito=debito,
            credito=credito,
            saldo=saldo,
            categoria=categoria,
        )
        if categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR:
            _enriquecer_pago_proveedor_usd(mov, state.proveedores)
        return mov

    def _cargar_cuenta_usd(
        self,
        wb: openpyxl.Workbook,
        state: CierreMensualState,
    ) -> int:
        ws = wb["Caja de Ahorro USD"]
        control_saldo = _ControlSaldo()
        movimientos_usd: list[MovimientoBancario] = []

        for fila, valores in enumerate(ws.iter_rows(min_row=4, max_col=4, values_only=True), start=4):
            a, b, _, d = valores
            desc_up = normalizar_texto(str(b or "").strip())

            if a is None and "SALDO INICIAL" in desc_up:
                control_saldo.fijar_saldo_inicial(parsear_decimal(d))
                continue
            if a is None:
                continue

            mov = self._construir_movimiento_usd(fila, valores, control_saldo, state)
            if mov is not None:
                movimientos_usd.append(mov)

        if control_saldo.descuadres > 0:
            self._registrar_hallazgo(
                state,
                Severidad.CRITICA,
                "DESCUADRE_SALDO_BANCO_USD",
                f"Se detectaron {control_saldo.descuadres} descuadre(s) de saldo acumulado en CA USD.",
                referencia="extracto_bancario.xlsx / Caja de Ahorro USD",
            )

        state.movimientos_banco.extend(movimientos_usd)
        return len(movimientos_usd)

    def _vincular_devoluciones_rechazo(self, state: CierreMensualState) -> int:
        """Anula pares (débito original, devolución por rechazo) que comparten OP e importe."""
        por_op = {m.nro_operacion: m for m in state.movimientos_banco if m.nro_operacion}
        vinculados = 0

        for mov in state.movimientos_banco:
            if mov.categoria != CategoriaMovimientoBanco.DEVOLUCION_RECHAZO:
                continue
            m_op = re.search(r"OP\s+(\d+)", normalizar_texto(mov.concepto))
            if not m_op:
                continue

            orig = por_op.get(m_op.group(1))
            if orig is None or orig.debito != mov.credito:
                continue

            orig.anulado_por_rechazo = True
            orig.nro_operacion_vinculada = mov.nro_operacion
            mov.anulado_por_rechazo = True
            mov.nro_operacion_vinculada = orig.nro_operacion
            vinculados += 1

            self._registrar_hallazgo(
                state,
                Severidad.ADVERTENCIA,
                "TRANSFERENCIA_RECHAZADA",
                (
                    f"Transferencia '{orig.concepto}' ({orig.fecha.strftime('%d/%m/%Y')}, "
                    f"OP {orig.nro_operacion}) por ARS {orig.debito:,.2f} fue rechazada y "
                    f"devuelta el {mov.fecha.strftime('%d/%m/%Y')} (OP {mov.nro_operacion}). "
                    "Se excluye como pago efectivo."
                ),
                referencia=f"OP {orig.nro_operacion} / OP {mov.nro_operacion}",
                monto=orig.debito,
                accion="Confirmar nuevo CBU con el proveedor y reprogramar el pago.",
            )
        return vinculados

    def _cargar_retenciones(self, path: Path, state: CierreMensualState) -> None:
        reader = csv.DictReader(_leer_texto_csv(path).splitlines(), delimiter=";")

        for fila, row in enumerate(reader, start=2):
            norm_row = {normalizar_texto(k): (v or "").strip() for k, v in row.items() if k}
            fecha, _ = parsear_fecha(norm_row.get("FECHA", ""))
            if fecha is None:
                continue

            importe_retenido = parsear_decimal(norm_row.get("IMPORTE RETENIDO", "0"))
            cbtes_raw = norm_row.get("COMPROBANTES", "")
            cbtes_norm = _parsear_comprobantes_retencion(cbtes_raw) if cbtes_raw else []

            if not cbtes_raw:
                self._registrar_hallazgo(
                    state,
                    Severidad.ADVERTENCIA,
                    "RETENCION_SIN_COMPROBANTE",
                    (
                        f"Retención {norm_row.get('IMPUESTO', '')} cert. "
                        f"{norm_row.get('NRO CERTIFICADO', '')} a {norm_row.get('RAZON SOCIAL', '')} "
                        f"({fecha.strftime('%d/%m/%Y')}) no especifica comprobante asociado."
                    ),
                    referencia=f"retenciones_practicadas.csv fila {fila}",
                    monto=importe_retenido,
                    accion="Imputar por base imponible / fecha en conciliación de pagos.",
                )

            state.retenciones.append(
                Retencion(
                    fecha=fecha,
                    nro_certificado=norm_row.get("NRO CERTIFICADO", ""),
                    cuit_retenido=normalizar_cuit(norm_row.get("CUIT RETENIDO", "")),
                    razon_social=norm_row.get("RAZON SOCIAL", ""),
                    impuesto=norm_row.get("IMPUESTO", ""),
                    base_imponible=parsear_decimal(norm_row.get("BASE IMPONIBLE", "0")),
                    alicuota=parsear_decimal(norm_row.get("ALICUOTA", "0")),
                    importe_retenido=importe_retenido,
                    comprobantes=cbtes_norm,
                )
            )

    def run(self, state: CierreMensualState) -> SkillResult:
        banco_path = self.settings.extracto_bancario_path
        ret_path = self.settings.retenciones_path
        errores = [
            f"No se encontró {p}" for p in (banco_path, ret_path) if not p.exists()
        ]
        if errores:
            return SkillResult(
                skill_name=self.metadata.name,
                ok=False,
                resumen="Faltan archivos de banco o retenciones.",
                errores=errores,
            )

        alias_a_cuit = _construir_indice_alias(state.proveedores)
        wb = openpyxl.load_workbook(banco_path, data_only=True)
        try:
            stats_ars = self._cargar_cuenta_ars(wb, state, alias_a_cuit)
            movimientos_usd = self._cargar_cuenta_usd(wb, state)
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
                f"Banco y retenciones normalizados: {stats_ars.movimientos} mov. ARS "
                f"({stats_ars.continuaciones} líneas unidas, {stats_ars.cortes} cortes de página), "
                f"{movimientos_usd} mov. USD, {pagos_prov} pagos efectivos a proveedores, "
                f"{rechazos_vinculados} rechazo(s) anulado(s), {len(state.retenciones)} retenciones."
            ),
            metricas={
                "movimientos_ars": stats_ars.movimientos,
                "movimientos_usd": movimientos_usd,
                "continuaciones_unidas": stats_ars.continuaciones,
                "cortes_pagina_filtrados": stats_ars.cortes,
                "pagos_proveedores_efectivos": pagos_prov,
                "rechazos_anulados": rechazos_vinculados,
                "retenciones": len(state.retenciones),
            },
        )
