# Decisiones

## Cómo correrlo

### Requisitos
- **Opción A (sin instalar Python ni librerías):** Docker + Docker Compose.
- **Opción B (local con Python):** Python 3.11+ (probado con Python 3.14.7).
- Opcional (recomendado para visión de comprobantes escaneados y resolución agéntica de casos ambiguos): una API key gratuita de Google AI Studio (`GEMINI_API_KEY`).

### Configuración previa (opcional para modo IA)
Copiar `.env.example` a `.env` y completar `GEMINI_API_KEY` (si se omite, el sistema corre igualmente en modo determinista sin llamadas a LLM):
```bash
cp .env.example .env
```

### Ejecución con un solo comando

**Opción A — Con Docker (sin instalar Python ni dependencias):**
```bash
docker compose up --build
```
Genera el Excel directamente en `salida/conciliacion_noviembre_2026.xlsx`.

**Opción B — Local en un solo comando (Linux / macOS):**
```bash
./run.sh
```
*(Crea `.venv` e instala dependencias automáticamente la primera vez y luego ejecuta `conciliar`. Si tenés `uv` instalado, también funciona `uv run main.py`.)*

**Opción C — Instalación manual y tests (desarrollo):**
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
conciliar
pytest -v
```

## Decisiones

### 1. Arquitectura: Orquestador + Skills (enfoque híbrido determinista + IA)
- **Elección de Python como lenguaje principal:** se eligió Python porque reúne el ecosistema perfecto para las cuatro necesidades centrales de la prueba:
  1. **Documentos y planillas contables:** `pymupdf` para leer PDFs digitales y renderizar escaneados a PNG, y `openpyxl` para leer extractos/libros con formatos distintos y generar el Excel final con fórmulas vivas y formato contable.
  2. **Exactitud numérica y tipado de dominio:** módulo estándar `decimal.Decimal` (indispensable para evitar errores de punto flotante en importes contables) combinado con `Pydantic v2` para validar el estado compartido y los esquemas de salida.
  3. **Ecosistema nativo de agentes y LLMs:** integración directa con el SDK oficial `google-genai` (*structured outputs* validados contra modelos Pydantic y visión multimodal) y `rapidfuzz` para cruce aproximado de razones sociales truncadas o abreviadas.
  4. **Legibilidad, testing y portabilidad:** permite estructurar un diseño limpio de Orquestador + *skills*, validarlo con `pytest` y ejecutarlo en un solo comando tanto localmente (`./run.sh`) como en contenedor (`docker compose up --build`).
- **Separación entre cálculo contable y razonamiento IA:** la aritmética (importes, retenciones, diferencias de cambio y cuadre de saldos) se implementa de forma determinista en Python usando `decimal.Decimal` para evitar errores de punto flotante o alucinaciones. El LLM se reserva para tareas con ambigüedad o documentos no estructurados (PDFs escaneados, fotos `.jpg`, cheques sin beneficiario, pagos agrupados/parciales y redacción del resumen ejecutivo).
- **Orquestador central (`OrquestadorCierre`):** coordina 6 *skills* desacoplados organizados en 4 fases (`ingesta` → `conciliacion_compras` → `conciliacion_pagos` → `auditoria_reporte`) respetando dependencias declaradas (`depends_on`), mantiene un estado tipado compartido (*blackboard* `CierreMensualState` con Pydantic v2), gestiona una segunda pasada de escalamiento (`resolve_escalated`) para casos ambiguos y verifica invariantes contables antes de exportar el Excel.
- **Un único LLM multimodal (`gemini-3.5-flash-lite`) para todos los agentes:** se eligió un solo modelo base en lugar de combinar múltiples proveedores o modelos `pro` por tres razones:
  1. Requiere una única `GEMINI_API_KEY` gratuita sin fricción para quien evalúe el repositorio.
  2. `gemini-3.5-flash-lite` es el modelo recomendado vigente en el tier gratuito de Google AI Studio y ofrece buena latencia y estabilidad.
  3. Soporta nativamente visión multimodal (PDFs escaneados renderizados a PNG 180 DPI + fotos `.jpg`) y *structured outputs* con Pydantic.
  La especialización multi-agente se logra por diseño (cada skill tiene su propio rol, *system prompt*, contexto acotado y esquema de salida) mientras la aritmética corre de forma determinista en Python.
- **Cliente LLM agnóstico y degradación controlada (`src/conciliacion/llm.py`):** `LLMClient` usa el SDK oficial `google-genai` con salidas estructuradas en JSON, soporte multimodal y reintentos con *backoff* exponencial ante límites de frecuencia (`429`/`503`). Si no hay `GEMINI_API_KEY`, el sistema continúa ejecutando todas las etapas deterministas sin fallar.
- **Stack minimalista sin `pandas` ni OCR local:**
  - *Sin `pandas`:* se lee y escribe directamente con `openpyxl` hacia modelos Pydantic para mantener exactitud en `Decimal` (evitando `float64`), controlar planillas no tabulares (cortes de página, subtotales y líneas cortadas), escribir fórmulas vivas con formato contable y mantener livianos `.venv` y Docker.
  - *Sin OCR local:* se evitó instalar binarios/modelos pesados de OCR clásico (Tesseract/EasyOCR, frágiles en escaneos y fotos) aprovechando directamente la visión multimodal de Gemini hacia JSON tipado con Pydantic y caché local (`.cache/facturas_vision.json`).

#### Cómo cambiar de modelo o proveedor LLM
Ninguna de las 6 *skills* importa el SDK de `google-genai` directamente: todas interactúan únicamente con la interfaz de `LLMClient` (`enabled`, `generate_text` y `extract_structured`). Por eso, cambiar de modelo o proveedor no requiere modificar ninguna skill:
1. **Cambiar a otro modelo dentro de Gemini** (ej. `gemini-2.5-flash` o `gemini-2.5-pro`): no requiere cambios de código; basta con actualizar `LLM_MODEL` en `.env` (o pasar la variable de entorno al ejecutar). Si se quiere cambiar el valor por defecto del proyecto, se edita en `src/conciliacion/config.py`, `.env.example` y `docker-compose.yml`.
2. **Cambiar a otro proveedor** (ej. OpenAI, Anthropic u Ollama local): solo requiere ajustar 3 archivos:
   - `pyproject.toml`: agregar el SDK del proveedor elegido (ej. `openai`, `anthropic` o cliente HTTP para Ollama).
   - `src/conciliacion/config.py` (junto con `.env.example` y `docker-compose.yml`): incorporar la variable de entorno de credenciales o URL del proveedor (ej. `OPENAI_API_KEY`, `ANTHROPIC_API_KEY` u `OLLAMA_BASE_URL`).
   - `src/conciliacion/llm.py`: implementar la rama del nuevo `llm_provider` en `_init_client()`, `generate_text()` y `extract_structured()` manteniendo la misma firma (texto libre, JSON validado contra un esquema Pydantic y adjunto de imagen en `file_bytes` / `mime_type`).
3. **Requisitos y caché al cambiar de modelo:**
   - El modelo elegido debe soportar **visión multimodal** (para leer los 6 PDFs escaneados convertidos a PNG y la foto `.jpg` en `FacturasSkill`) y **salidas JSON estructuradas**.
   - Para forzar que el nuevo modelo regenere todas las salidas IA en lugar de reutilizar las anteriores, eliminar la carpeta local `.cache/` antes de ejecutar.

### 2. Diseño e implementación de la fase de ingesta

#### Paso A — Utilidades comunes de normalización (`src/conciliacion/parsing.py`)
Para que todos los *skills* trabajen bajo una misma representación canónica:
- **CUIT (`normalizar_cuit`):** unifica variantes sin guiones (`30762856489`) y con guiones (`30-76285648-9`) a `XX-XXXXXXXX-X`.
- **Punto de venta y número (`normalizar_pv_numero`):** normaliza formatos como `5-16795`, `0001-15785` o `00004-00016291` al estándar `0004-00016291` (4 dígitos de PV si ≤ 9999 + 8 dígitos de número) para lograr claves idénticas entre PDFs y Excel.
- **Tipo de comprobante (`normalizar_tipo_comprobante`):** unifica `FA`, `Factura A`, `FACT. (A)`, `COD. 01`, `NC A`, `COD. 03`, etc. al enum `TipoComprobante`.
- **Importes (`parsear_decimal`):** convierte valores numéricos, formato argentino (`$ 1.917.992,75`, negativos entre paréntesis `(537.611,37)`) y formato anglosajón (`ARS 8,204,783.04`) a `Decimal` con 2 decimales.
- **Fechas (`parsear_fecha`):** interpreta fechas nativas de Excel, `DD/MM/YYYY`, `YYYY-MM-DD`, `DD-Mon-YYYY` (`17-Nov-2026`), `DD/MM/YY` y advierte sobre fechas ambiguas potencialmente invertidas en `MM/DD/YYYY` dentro del período de cierre (ej. `11/05/2026` en el libro de noviembre → `05/11/2026`).

#### Paso B — Skill `LibroComprasSkill` (`src/conciliacion/skills/libro_compras.py`)
Parsea las 4 hojas de `data/libro_compras.xlsx` en orden de dependencia interna:
1. **`Proveedores` (30):** construye el padrón maestro indexado por CUIT (razón social, condición IVA, moneda habitual y `Alias CBU`).
2. **`Cotizaciones` (46):** carga cotizaciones diarias USD BNA comprador y vendedor.
3. **`Pendientes Octubre` (32):** carga facturas impagas o con pago a cuenta al 31/10/2026 (calculando `saldo = total - pagado` cuando la fórmula Excel de la columna H viene sin caché bajo `openpyxl`).
4. **`Noviembre` (63 registros):** omite `SUBTOTAL 1RA QUINCENA` y `TOTAL NOVIEMBRE`, normaliza cada fila y valida:
   - **CUITs faltantes:** completa el CUIT faltante de fila 35 (*Telecomunicaciones Pampa*) cruzando por similitud de razón social contra `Proveedores` y emite una advertencia (`CUIT_FALTANTE_LIBRO`).
   - **Validación de CUITs contra padrón (en vez de Módulo 11):** dado que los datos del ejercicio son ficticios, los CUITs no cumplen el dígito verificador AFIP; validar contra el padrón `Proveedores` permite detectar errores reales de tipeo sin falsos positivos (ej. fila 62 *Laboratorio Calidad Austral*: `30-60668276-0` vs `30-60368276-0`).
   - **Control aritmético interno:** detecta filas donde `Neto + NoGravado + IVA + Percepciones != Total` (fila 37 *Seguridad Integral*: diferencia de `$360.000,00`; fila 42 *Serv. Informáticos Patagonia*: diferencia de `$100,00`).

#### Paso C — Skill `BancoRetencionesSkill` (`src/conciliacion/skills/banco_retenciones.py`)
Depende de `libro_compras` para disponer del padrón de proveedores y sus `Alias CBU`:
1. **`Cuenta Corriente ARS` (2.890 movimientos):**
   - Filtra cabecera, `SALDO ANTERIOR`, los 8 cortes de página (`SALDO TRANSPORTADO` + encabezados repetidos) y concatena las **63 filas de continuación de texto** (donde `Concepto` viene cortado a 34 caracteres).
   - Verifica el cuadre del saldo acumulado movimiento a movimiento (cierre exacto sin diferencias).
   - Clasifica cada movimiento en `CategoriaMovimientoBanco` separando pagos a proveedores del ruido operativo (cobranzas, Impuesto Ley 25.413, SIRCREB, comisiones e IVA s/comisión, AFIP VEPs F.931/F.2002, haberes, débitos automáticos y plazos fijos).
   - Resuelve el proveedor de cada egreso mediante CUIT (`TRF INMEDIATA CUIT`), `Alias CBU` (`PAGO PROVEEDORES`) y *fuzzy matching* con expansión de abreviaturas argentinas (`DISTRIB.`, `MANT.`, `SERV.`, `IND.`) vía `rapidfuzz`. Todos los pagos por transferencia ARS/USD quedan asociados a su CUIT; únicamente los 3 `CHEQUE CLEARING` (sin beneficiario en el extracto) quedan para resolución en conciliación de pagos.
   - Registra alerta informativa cuando `Fecha != Fecha Valor` por clearing de cheques.
2. **Transferencias rechazadas y devoluciones:** detecta `DEVOLUCION TRANSF. RECHAZADA - CBU INEXISTENTE OP 737284486`, la cruza por `Nro. Operación` contra el débito original (`DEB. TRANSF TELECOMUNICACIONES OP-2188`), marca ambos como `anulado_por_rechazo=True` y genera un hallazgo `TRANSFERENCIA_RECHAZADA`.
3. **`Caja de Ahorro USD` (12 movimientos):** parsea fechas en texto `DD/MM/YY` e `Importe` con signo (`+/-`), verifica el saldo acumulado en USD e identifica los 2 pagos en dólares a `NUBESOFT S.A.`.
4. **`retenciones_practicadas.csv` (8 retenciones):** lee el archivo en UTF-8 (`utf-8-sig`) con fallback a `cp1252` y delimitador `;`, normaliza importes y alícuotas, y reporta las 2 retenciones de *Climatización Integral* sin comprobante asociado (`RETENCION_SIN_COMPROBANTE`).

#### Paso D — Skill `FacturasSkill` (`src/conciliacion/skills/facturas.py`)
Procesa los 66 archivos de `data/facturas/` (con soporte para `comprobante_asociado` en `Comprobante` para vincular Notas de Crédito):
1. **PDFs corruptos (1):** captura el error al abrir `Factura A 0004-00022981.pdf` sin interrumpir el pipeline y registra hallazgo crítico `ARCHIVO_CORRUPTO`.
2. **PDFs digitales con texto embebido (58):** soporta las **3 plantillas presentes**:
   - *AFIP/ARCA estándar (`COD. XX`):* extrae múltiples alícuotas de IVA sumadas (`27%`, `21%`, `10,5%`), percepciones (`Importe Otros Tributos`), moneda extranjera (`USD`/`EUR`), tipo de cambio y `Comprobante asociado`. En Factura B/C sin IVA discriminado asigna el `Subtotal` a `no_gravado_exento` (una Factura B recibida por un Responsable Inscripto no genera crédito fiscal computable).
   - *ERP moderno:* formato `FACT. (A) N° ...`, fecha `DD-Mon-YYYY` e importes en formato anglosajón (`8,204,783.04`).
   - *Plantilla simple:* fecha `YYYY/MM/DD` y datos del emisor al pie.
3. **Agrupación inteligente de páginas y controles fiscales:**
   - Agrupa páginas por `(Punto de Venta, Comp. Nro)`: separa automáticamente `transportes_andinos_nov.pdf` (2 facturas distintas en 1 PDF) y tolera páginas invertidas (`Factura A 0003-00004072.pdf`).
   - Excluye `FIR_23502.pdf` por ser un Remito (`COD. 91`, *Documento no válido como factura*).
   - Detecta duplicado físico (`papelera_factura.pdf` == `papelera_del_sur_FA_0004-00016291.pdf`), factura emitida a otro CUIT receptor (`FC_0002-00002674.pdf`), comprobantes fuera del período `2026-11` y el error aritmético propio de `servicios_fact_8951.pdf` (`$100,00` de diferencia entre suma de conceptos y total impreso).
4. **PDFs escaneados (6) + imagen `.jpg` (1):** se renderizan las páginas escaneadas a PNG (180 DPI) con `pymupdf` y se extraen con **Gemini Vision (`gemini-3.5-flash-lite`)** hacia un esquema Pydantic con campos numéricos tipados (`float`) y caché local `.cache/facturas_vision.json`. En la prueba real contra la API, los 7 archivos se extrajeron con `dif=0.00` al centavo (incluyendo la detección automática de que `scan_5987.pdf` es un escaneo duplicado de `Factura A 0005-00004644.pdf`), y el *backoff* exponencial absorbió 3 errores transitorios `503 UNAVAILABLE` sin fallar.

### 3. Diseño e implementación de la fase de conciliación

#### Skill `ConciliacionComprasSkill` (`src/conciliacion/skills/conciliacion_compras.py`)
- **Detección de duplicados internos:** detecta y aísla filas repetidas dentro del propio Libro (`FA 0003-00021242` de *Alquileres Ind. Oeste*, fila 44) con ajuste negativo completo.
- **Cruce en dos niveles:**
  1. *Exacto* por clave normalizada (`CUIT|Tipo|PV-Número`).
  2. *Aproximado* para detectar errores de tipeo en la clave: emparejó `Transportes del Litoral` (PV `0003` en Libro vs `0002` en PDF) y `Laboratorio Calidad Austral` (CUIT `30-60668276-0` en Libro vs `30-60368276-0` en PDF).
- **Control columna por columna e impacto fiscal:** compara `Neto Gravado`, `No Gravado/Exento`, `IVA`, `Percepciones`, `Total`, `Fecha`, conversiones `USD` contra la hoja `Cotizaciones` (TC BNA vendedor) y `EUR` contra el tipo de cambio impreso en el comprobante o registrado en el Libro. Detecta IVA indebido en Factura B (`-$165.095,23` en *Química del Plata*), error de transposición (`-$360.000,00` en *Seguridad Integral*), percepción omitida (`+$21.762,40` en *Envases Litoral*), redondeo (`+$0,02` en *Catering Oeste*), factura omitida del libro (`+$151.181,03` en *Limpieza Total*), comprobantes sin respaldo/corrupto (*Consultora Delta* y *Mant. Edilicio Sur*), factura de otro receptor (`FC_0002-00002674.pdf`) y comprobantes de otro período (28/10 y 01/12).
- **Escalamiento IA en lote:** envía únicamente los 15 ítems no-`OK` a Gemini (`resolve_escalated()`, con caché `.cache/compras_diagnosticos.json`) para generar un diagnóstico contable accionable para cada discrepancia.

#### Skill `ConciliacionPagosSkill` (`src/conciliacion/skills/conciliacion_pagos.py`)
- **Universo exigible (92 comprobantes):** consolida las 32 facturas de `Pendientes Octubre` (ya normalizadas por `LibroComprasSkill`), las facturas/ND válidas de noviembre (excluyendo duplicados y otro receptor) y la factura de diciembre `FA 0003-00001597` (con `saldo_al_cierre_nov = 0` por haberse emitido el `01/12`).
- **Aplicación automática de NC y Retenciones:** descuenta las 4 Notas de Crédito a sus facturas asociadas (dejando `COMPENSADA_NC` en *Gráfica Moderna* y detectando `SALDO_A_FAVOR` de `$537.611,37` en *Envases Litoral* porque la factura se pagó el 17/11 antes de recibir la NC el 18/11) y aplica las 8 retenciones (imputando las 2 de *Climatización Integral* sin nro. de factura por coincidencia exacta de `Base Imponible == Neto Gravado`).
- **Pasada 1 (determinista):** resuelve 77/84 pagos efectivos por referencia explícita `FC`, coincidencia `CUIT + importe` (incluyendo pagos parciales/en cuotas, pagos USD en `CA_USD`, pago EUR cancelado en ARS, redondeos ≤ `$1,00` y el pago de `$1.062.920,91` en *Serv. Informáticos Patagonia*), detecta pagos anticipados y marca `PAGO_DUPLICADO` en *Mant. Edilicio Sur* (`FA 0003-00009693`, pagada el 15/12 y repetida el 21/12).
- **Pasada 2 (Agente LLM + Guardrail aritmético en Python + fallback determinista):** los 7 pagos restantes se escalan a `resolve_escalated()`. Gemini resolvió los 5 casos complejos (los 3 pagos agrupados de *Papelera del Sur*, *Química del Plata* y *Transportes Andinos*, y los 2 cheques `CHEQUE CLEARING` identificables por importe exacto y fecha) y dejó correctamente sin match los 2 pagos sin factura (`OP 256632161` a CUIT desconocido y `CHEQUE CLEARING N° 18022617`). Cada propuesta del LLM pasa por validación aritmética estricta en Python antes de aceptarse.
- **Corte contable y Diferencia de Cambio:** separa `pagado_en_noviembre`, `pagado_en_diciembre`, `saldo_al_cierre_nov` (al 30/11) y `saldo_pendiente` (al 31/12), y calcula la diferencia de cambio en ARS de los pagos USD de *Nubesoft* contra el TC BNA vendedor del `16/11/2026` (`+$41.219,96` y `-$28.795,10`).

#### Compuerta de invariantes globales (`OrquestadorCierre._verificar_invariantes`)
Antes de iniciar la fase `auditoria_reporte`, el Orquestador (`src/conciliacion/orchestrator.py`) audita de forma independiente la consistencia global sobre `state.pagos_efectivos_proveedores`: verifica que ninguna operación bancaria esté sobre-imputada por encima de su débito real y que el 100% de los 84 pagos efectivos quede asignado o listado en `pagos_no_identificados`.

### 4. Diseño del entregable Excel (`ReporteAuditorSkill` — `src/conciliacion/skills/reporte_auditor.py`)
El archivo `salida/conciliacion_noviembre_2026.xlsx` se diseñó pensando en el flujo real de trabajo de un contador al cerrar el mes, estructurado en **6 hojas vinculadas mediante fórmulas de Excel** (`=SUM`, `=SUMIF`, `=SUMIFS`, `=COUNTIF`, `=COUNTIFS`) sin mezclar nunca monedas (`ARS`, `USD` y `EUR` suman por separado):
1. **`Resumen Ejecutivo`:** cuadre del Libro IVA Compras original vs. ajustes vs. base validada para `F.2002`, distribución de estados, resumen de pagos y deuda por moneda con doble corte (`30/11/2026` y `31/12/2026`), distribución de estados de pago y **Resumen Ejecutivo** redactado por Gemini con caché local (`.cache/resumen_ejecutivo.json`) bajo el guardrail numérico detallado abajo.
2. **`Compras vs Comprobantes`:** detalle completo de los 66 ítems ordenados priorizando anomalías, con importes del Libro, PDF, ajustes por columna fiscal (`Neto`, `No Gravado`, `IVA`, `Percepciones`, `Total`), detalle de diferencias y diagnóstico contable IA.
3. **`Pagos y Pendientes`:** detalle de los 92 comprobantes exigibles con fórmulas por fila (`Neto a Pagar`, `Saldo al 30/11`, `Total Pagado Banco`, `Saldo al 31/12`), `Diferencia de Cambio (ARS)`, `Nro. Operación` bancaria, `Método Match` (`determinista` vs `agente_llm`) y totales separados por moneda.
4. **`Cta Cte por Proveedor`:** cuenta corriente consolidada de los 30 proveedores vinculada dinámicamente con `SUMIFS`/`COUNTIFS` hacia `Pagos y Pendientes`.
5. **`Hallazgos y Banco`:** todas las alertas priorizadas (`CRITICA` → `ADVERTENCIA` → `INFO`), pagos no identificados, transferencias rechazadas/devueltas y resumen de otros movimientos bancarios por categoría (Ley 25.413, SIRCREB, comisiones, IVA s/comisiones, VEPs AFIP, haberes, servicios e inversiones).
6. **`Retenciones y Bitácora`:** detalle de las 8 retenciones practicadas (con su imputación por Base Imponible cuando falta el nro. de comprobante) y bitácora completa de ejecución del Orquestador y cada skill.

**Caché automático de valores de fórmulas (`src/conciliacion/excel_cache.py`):**
Al abrir el `.xlsx` generado por `openpyxl` desde visores móviles o web rápidos (WhatsApp, Gmail, Android/iOS), las celdas con fórmulas se mostraban en `0` porque `openpyxl` escribe la etiqueta `<f>` (fórmula viva) pero deja vacía la etiqueta `<v>` (valor precalculado), y esos visores no ejecutan un motor de cálculo como Excel de escritorio o LibreOffice.
- **Alternativas descartadas:** reemplazar fórmulas por números estáticos (se perdía la auditabilidad dinámica en Excel) o instalar LibreOffice *headless* para re-guardar el archivo (sumaba cientos de MB y dependencias del sistema operativo al entorno y a Docker).
- **Solución elegida:** tras `wb.save()`, `inyectar_cache_formulas()` evalúa en Python puro con `Decimal` las **846 fórmulas** del libro (`SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS` y operaciones `+/-`, con resolución recursiva entre hojas) e inyecta únicamente el `<v>` correspondiente en el XML del `.xlsx` sin tocar fórmulas, estilos ni formatos. Así el archivo mantiene sus fórmulas vivas para el contador en Excel y se visualiza completo desde cualquier celular o preview, verificado automáticamente con `data_only=True` en `tests/test_reporte.py`.

**Guardrail numérico sobre el Resumen Ejecutivo IA (`_validar_importes_resumen`):**
Durante las pruebas en vivo se detectó que un LLM liviano redactando en texto libre podía alterar un dígito al re-formatear montos crudos o mezclar categorías independientes de compras. Para impedir cualquier alucinación numérica en el Excel final, se implementaron cuatro capas de control en `ReporteAuditorSkill`:
- **Totales pre-formateados y alineados con las tablas:** todos los importes se envían en el JSON ya formateados en notación argentina (`_fmt_ar()`, ej. `146.389.011,45`), incluyendo explícitamente tanto los **saldos netos** que muestra la Tabla 3 (`ARS 69.212.610,06` al 30/11 y `ARS 7.987.861,66` al 31/12) como la **deuda bruta**, los **saldos a favor** y el desglose mutuamente excluyente de las 15 anomalías de compras.
- **Generación determinista (`temperature=0.0`):** reduce la variabilidad del texto al copiar importes literales del JSON.
- **Validación automática en Python (`_validar_importes_resumen`):** extrae mediante regex todos los importes con decimales presentes en la respuesta del LLM (y en la caché) y verifica que cada uno exista en el conjunto de `importes_permitidos` auditados (tolerancia ≤ `$0,01`).
- **Fallback seguro:** si el modelo altera o inventa siquiera un importe, el texto IA se descarta automáticamente con una advertencia en el log y se escribe en el Excel el resumen determinista construido directamente desde los totales en `Decimal`.

### Registro de cambios
- **Arquitectura base y cliente LLM:** creación del paquete `src/conciliacion/` (`config.py`, `models.py`, `llm.py`, `orchestrator.py`, `cli.py`, contrato `skills/base.py`), manejo de reintentos con *backoff* exponencial y configuración del modelo multimodal gratuito `gemini-3.5-flash-lite`.
- **Fase de ingesta (`parsing.py`, `libro_compras.py`, `banco_retenciones.py`, `facturas.py`):** normalización canónica de CUITs/comprobantes/importes/fechas, parseo de las 4 hojas del libro, extracto ARS/USD (con anulación de rechazos y control de saldo acumulado), retenciones CSV y 3 plantillas de PDF + Gemini Vision sobre PNG 180 DPI para escaneos y fotos.
- **Fase de conciliación e invariantes (`conciliacion_compras.py`, `conciliacion_pagos.py`, `orchestrator.py`):** cruce en dos niveles del Libro IVA Compras con diagnósticos IA, conciliación de pagos en dos pasadas (reglas deterministas + agente LLM con guardrail aritmético y fallback), cálculo de diferencia de cambio USD y verificación global de invariantes.
- **Entregable Excel y guardrail de auditoría (`reporte_auditor.py`, `excel_cache.py`):** generación de `salida/conciliacion_noviembre_2026.xlsx` (6 hojas con fórmulas vivas + valores cacheados `<v>` inyectados para visores móviles/web sin motor de cálculo) y validación automática en Python (`_validar_importes_resumen`, `temperature=0.0`, totales pre-formateados alineados a la Tabla 3) para impedir alucinaciones numéricas en el Resumen Ejecutivo IA.
- **Refactors de legibilidad y modelo (`facturas.py`, `banco_retenciones.py`, `conciliacion_pagos.py`, `models.py`):** descomposición en helpers cohesivos (`_ControlSaldo`, `_ContadoresIngesta`, `_StatsCuentaARS`, sub-etapas de universo/pasadas/recálculo en `ConciliacionPagosSkill`), propiedad `CierreMensualState.pagos_efectivos_proveedores` como fuente única de verdad y deduplicación de observaciones en pagos.
- **Ejecución en un solo comando y testing (`run.sh`, `Dockerfile`, `docker-compose.yml`, `tests/`):** empaquetado local y Docker sin `root` (con resolución portable de `base_dir` en `config.py`) y suite automatizada de 7 pruebas en `pytest`.

## Uso de IA para programar

- Se utilizó el asistente de programación (Antigravity CLI) de forma iterativa y guiada durante todo el desarrollo:
  - **Análisis del dominio y de los datos:** Consulta de conceptos contables e impositivos argentinos (Responsable Inscripto, IVA discriminado, Factura B/C, retenciones Ganancias RG 830 / IIBB, percepciones, SIRCREB, Ley 25.413, clearing de cheques, diferencia de cambio y corte mensual).
  - **Diseño de arquitectura y elección de stack:** brainstorming de frameworks/librerías, definición de la arquitectura híbrida (Orquestador + 6 *skills* con Pydantic v2 y aritmética determinista en `Decimal`) y selección de un único modelo gratuito multimodal (`gemini-3.5-flash-lite`)
  - **Implementación y depuración paso a paso:** generación y refinamiento de los 6 *skills* (`facturas`, `libro_compras`, `banco_retenciones`, `conciliacion_compras`, `conciliacion_pagos`, `reporte_auditor`), las utilidades de normalización (`parsing.py`), el orquestador (`orchestrator.py`), la verificación de invariantes y la corrección de casos borde detectados en ejecución real (fórmulas sin caché en `Pendientes Octubre`, PDFs multicomprobante, PDF corrupto, remito `COD. 91` y renderizado PNG 180 DPI para Vision LLM).
  - **Control de calidad y testing:** escritura de la suite automatizada en `pytest` (`test_smoke.py`, `test_ingesta.py`, `test_conciliacion.py`, `test_reporte.py`) e inspección visual y de fórmulas del Excel generado en `salida/conciliacion_noviembre_2026.xlsx`.
  - **Documentación continua:** creación de una skill local del workspace (`.agents/skills/documentar-decisiones/SKILL.md`) para mantener actualizado `DECISIONES.md` a medida que evolucionaba el código.
