"""Modelos de dominio contable y estado compartido del cierre mensual."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from enum import Enum
from typing import Any

from pydantic import BaseModel, Field


class Moneda(str, Enum):
    ARS = "ARS"
    USD = "USD"
    EUR = "EUR"


class TipoComprobante(str, Enum):
    FA = "FA"
    FB = "FB"
    FC = "FC"
    NC_A = "NC A"
    NC_B = "NC B"
    NC_C = "NC C"
    ND_A = "ND A"
    ND_B = "ND B"
    ND_C = "ND C"
    OTRO = "OTRO"


class Severidad(str, Enum):
    CRITICA = "CRITICA"
    ADVERTENCIA = "ADVERTENCIA"
    INFO = "INFO"


class CategoriaMovimientoBanco(str, Enum):
    PAGO_PROVEEDOR = "PAGO_PROVEEDOR"
    COBRANZA_CLIENTE = "COBRANZA_CLIENTE"
    IMPUESTO_BANCARIO = "IMPUESTO_BANCARIO"
    COMISION_BANCARIA = "COMISION_BANCARIA"
    IVA_COMISION = "IVA_COMISION"
    IMPUESTO_AFIP = "IMPUESTO_AFIP"
    HABERES = "HABERES"
    SERVICIO_DEB_AUTO = "SERVICIO_DEB_AUTO"
    INVERSION = "INVERSION"
    DEVOLUCION_RECHAZO = "DEVOLUCION_RECHAZO"
    OTRO = "OTRO"


class EstadoConciliacionCompra(str, Enum):
    OK = "OK"
    CON_DIFERENCIAS = "CON_DIFERENCIAS"
    SOLO_EN_LIBRO = "SOLO_EN_LIBRO"
    SOLO_EN_FACTURAS = "SOLO_EN_FACTURAS"
    DUPLICADO_EN_LIBRO = "DUPLICADO_EN_LIBRO"
    FUERA_DE_PERIODO = "FUERA_DE_PERIODO"
    OTRO_RECEPTOR = "OTRO_RECEPTOR"


class EstadoPago(str, Enum):
    PAGADA = "PAGADA"
    PAGADA_PARCIAL = "PAGADA_PARCIAL"
    PENDIENTE = "PENDIENTE"
    PAGO_RECHAZADO = "PAGO_RECHAZADO"
    PAGO_DUPLICADO = "PAGO_DUPLICADO"
    COMPENSADA_NC = "COMPENSADA_NC"
    SALDO_A_FAVOR = "SALDO_A_FAVOR"


# ---------------------------------------------------------------------------
# Entidades de entrada normalizadas
# ---------------------------------------------------------------------------


class Comprobante(BaseModel):
    """Comprobante extraído de data/facturas/ (PDF digital, escaneado o imagen)."""

    archivo: str
    metodo_extraccion: str = "pendiente"  # "pymupdf" | "vision_llm"
    fecha: date | None = None
    tipo: TipoComprobante = TipoComprobante.OTRO
    punto_venta: str = ""
    numero: str = ""
    cuit_emisor: str = ""
    razon_social_emisor: str = ""
    cuit_receptor: str = ""
    cae: str = ""
    comprobante_asociado: str = ""
    moneda: Moneda = Moneda.ARS
    tipo_cambio: Decimal | None = None
    neto_gravado: Decimal = Decimal("0.00")
    no_gravado_exento: Decimal = Decimal("0.00")
    iva: Decimal = Decimal("0.00")
    percepciones: Decimal = Decimal("0.00")
    total: Decimal = Decimal("0.00")
    confianza: float = 1.0
    observaciones: list[str] = Field(default_factory=list)

    @property
    def es_nota_credito(self) -> bool:
        return self.tipo in {TipoComprobante.NC_A, TipoComprobante.NC_B, TipoComprobante.NC_C}

    @property
    def clave_comprobante(self) -> str:
        return f"{self.cuit_emisor}|{self.tipo.value}|{self.punto_venta}-{self.numero}"


class RegistroLibro(BaseModel):
    """Fila normalizada de la hoja Noviembre de libro_compras.xlsx."""

    fila_excel: int
    fecha: date | None = None
    fecha_raw: str = ""
    tipo: TipoComprobante = TipoComprobante.OTRO
    punto_venta: str = ""
    numero: str = ""
    cuit: str = ""
    proveedor: str = ""
    neto_gravado: Decimal = Decimal("0.00")
    no_gravado_exento: Decimal = Decimal("0.00")
    iva: Decimal = Decimal("0.00")
    percepciones: Decimal = Decimal("0.00")
    total: Decimal = Decimal("0.00")
    moneda: Moneda = Moneda.ARS
    observaciones: str = ""

    @property
    def clave_comprobante(self) -> str:
        return f"{self.cuit}|{self.tipo.value}|{self.punto_venta}-{self.numero}"


class PendienteOctubre(BaseModel):
    """Factura de octubre impaga o parcialmente paga al 31/10/2026."""

    fila_excel: int
    fecha: date
    tipo: TipoComprobante
    punto_venta: str
    numero: str
    cuit: str
    proveedor: str
    total: Decimal
    pagado_a_cuenta: Decimal = Decimal("0.00")
    saldo_pendiente: Decimal


class Cotizacion(BaseModel):
    """Cotización diaria USD BNA tipo divisa."""

    fecha: date
    comprador: Decimal
    vendedor: Decimal


class Proveedor(BaseModel):
    """Maestro de proveedores (hoja Proveedores de libro_compras.xlsx)."""

    cuit: str
    razon_social: str
    condicion_iva: str = ""
    moneda_habitual: Moneda = Moneda.ARS
    alias_cbu: str = ""


class MovimientoBancario(BaseModel):
    """Movimiento normalizado de Cuenta Corriente ARS o Caja de Ahorro USD."""

    cuenta: str  # "CC_ARS" | "CA_USD"
    fila_excel: int
    fecha: date
    fecha_valor: date | None = None
    concepto: str
    referencia: str = ""
    nro_operacion: str = ""
    moneda: Moneda = Moneda.ARS
    debito: Decimal = Decimal("0.00")
    credito: Decimal = Decimal("0.00")
    saldo: Decimal = Decimal("0.00")
    categoria: CategoriaMovimientoBanco = CategoriaMovimientoBanco.OTRO
    cuit_detectado: str = ""
    alias_detectado: str = ""
    proveedor_detectado: str = ""
    anulado_por_rechazo: bool = False
    nro_operacion_vinculada: str = ""

    @property
    def es_pago_proveedor_efectivo(self) -> bool:
        return (
            self.categoria == CategoriaMovimientoBanco.PAGO_PROVEEDOR
            and not self.anulado_por_rechazo
        )


class Retencion(BaseModel):
    """Retención impositiva practicada a un proveedor (retenciones_practicadas.csv)."""

    fecha: date
    nro_certificado: str
    cuit_retenido: str
    razon_social: str
    impuesto: str
    base_imponible: Decimal
    alicuota: Decimal
    importe_retenido: Decimal
    comprobantes: list[str] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Resultados de conciliación y auditoría
# ---------------------------------------------------------------------------


class Hallazgo(BaseModel):
    """Alerta o discrepancia detectada por algún skill para el contador."""

    origen_skill: str
    severidad: Severidad
    categoria: str
    descripcion: str
    referencia: str = ""
    monto_impacto: Decimal | None = None
    accion_sugerida: str = ""


class ItemConciliacionCompra(BaseModel):
    """Resultado del cruce entre un registro del libro y un comprobante."""

    clave: str
    estado: EstadoConciliacionCompra
    registro_libro: RegistroLibro | None = None
    comprobante: Comprobante | None = None
    ajuste_neto: Decimal = Decimal("0.00")
    ajuste_no_gravado: Decimal = Decimal("0.00")
    ajuste_iva: Decimal = Decimal("0.00")
    ajuste_percepciones: Decimal = Decimal("0.00")
    diferencia_total: Decimal = Decimal("0.00")
    diferencias_detalle: list[str] = Field(default_factory=list)
    explicacion_ia: str = ""


class ImputacionPago(BaseModel):
    """Vínculo entre un movimiento bancario (o retención/NC) y un comprobante."""

    nro_operacion_banco: str = ""
    cuenta: str = ""
    fecha_pago: date | None = None
    monto_aplicado: Decimal = Decimal("0.00")
    moneda: Moneda = Moneda.ARS
    metodo_match: str = "determinista"  # "determinista" | "agente_llm"
    confianza: float = 1.0
    justificacion: str = ""


class ItemConciliacionPago(BaseModel):
    """Estado de pago consolidado de una factura exigible (noviembre u octubre)."""

    origen: str  # "NOVIEMBRE" | "PENDIENTE_OCTUBRE" | "DICIEMBRE"
    clave_comprobante: str
    cuit: str
    proveedor: str
    fecha_comprobante: date | None = None
    moneda: Moneda = Moneda.ARS
    total_factura: Decimal = Decimal("0.00")
    total_ars_contabilizado: Decimal = Decimal("0.00")
    pagado_a_cuenta_octubre: Decimal = Decimal("0.00")
    retenciones_aplicadas: Decimal = Decimal("0.00")
    notas_credito_aplicadas: Decimal = Decimal("0.00")
    neto_a_pagar: Decimal = Decimal("0.00")
    pagado_en_noviembre: Decimal = Decimal("0.00")
    pagado_en_diciembre: Decimal = Decimal("0.00")
    total_pagado_banco: Decimal = Decimal("0.00")
    saldo_al_cierre_nov: Decimal = Decimal("0.00")
    saldo_pendiente: Decimal = Decimal("0.00")
    diferencia_cambio: Decimal = Decimal("0.00")
    periodo_pago: str = "PENDIENTE"  # "2026-11" | "2026-12" | "2026-11 y 2026-12" | "PENDIENTE" | "COMPENSADA"
    estado: EstadoPago = EstadoPago.PENDIENTE
    imputaciones: list[ImputacionPago] = Field(default_factory=list)
    observaciones: list[str] = Field(default_factory=list)


class EventoOrquestador(BaseModel):
    """Entrada de trazabilidad de cada paso ejecutado por el Orquestador."""

    timestamp: datetime = Field(default_factory=datetime.now)
    fase: str
    skill: str
    estado: str  # "OK" | "ESCALADO" | "ERROR"
    detalle: str
    metricas: dict[str, Any] = Field(default_factory=dict)


class CierreMensualState(BaseModel):
    """Estado compartido (blackboard) coordinado por el Orquestador."""

    periodo: str = "2026-11"

    # Ingesta
    comprobantes: list[Comprobante] = Field(default_factory=list)
    libro_compras: list[RegistroLibro] = Field(default_factory=list)
    pendientes_octubre: list[PendienteOctubre] = Field(default_factory=list)
    cotizaciones: list[Cotizacion] = Field(default_factory=list)
    proveedores: dict[str, Proveedor] = Field(default_factory=dict)  # clave: CUIT normalizado
    movimientos_banco: list[MovimientoBancario] = Field(default_factory=list)
    retenciones: list[Retencion] = Field(default_factory=list)

    # Conciliación
    conciliacion_compras: list[ItemConciliacionCompra] = Field(default_factory=list)
    conciliacion_pagos: list[ItemConciliacionPago] = Field(default_factory=list)
    pagos_no_identificados: list[MovimientoBancario] = Field(default_factory=list)

    # Auditoría y reporte
    hallazgos: list[Hallazgo] = Field(default_factory=list)
    resumen_ejecutivo: str = ""
    ruta_excel_salida: str = ""
    bitacora: list[EventoOrquestador] = Field(default_factory=list)

    @property
    def pagos_efectivos_proveedores(self) -> list[MovimientoBancario]:
        """Movimientos de pago a proveedores no anulados por rechazo."""
        return [m for m in self.movimientos_banco if m.es_pago_proveedor_efectivo]

    def buscar_tc_bna(self, fecha: date | None) -> tuple[Decimal | None, date | None]:
        """Devuelve (tc_vendedor, fecha_cotizacion) USD BNA para la fecha o el último día hábil anterior."""
        if not fecha or not self.cotizaciones:
            return (None, None)
        anteriores = [c for c in self.cotizaciones if c.fecha <= fecha]
        if not anteriores:
            return (None, None)
        elegida = max(anteriores, key=lambda c: c.fecha)
        return (elegida.vendedor, elegida.fecha)
