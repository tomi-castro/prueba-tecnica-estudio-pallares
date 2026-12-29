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
- **Orquestador central (`OrquestadorCierre`):** coordina 6 *skills* desacoplados organizados en 4 fases (`ingesta` → `conciliacion_compras` → `conciliacion_pagos` → `auditoria_reporte`), mantiene un estado tipado compartido (*blackboard* `CierreMensualState` con Pydantic v2), gestiona una segunda pasada de escalamiento (`resolve_escalated`) para casos ambiguos y verifica invariantes contables antes de exportar el Excel. El orden de ejecución se resuelve dinámicamente mediante **ordenamiento topológico** a partir de `fase` y `depends_on` (en lugar de hardcodear la secuencia) para permitir registrar nuevas *skills* sin modificar el orquestador, independizarse del orden de registro y detectar de inmediato dependencias faltantes o circulares.
- **Un único LLM multimodal (`gemini-3.5-flash-lite`) para todos los agentes:** se eligió un solo modelo base en la nube en lugar de modelos locales o múltiples proveedores/`pro` por cuatro razones:
  1. **Hardware y reproducibilidad sin fricción:** correr modelos locales multimodales puede llegar a ser muy lento o inviable, ya que depende completamente del hardware; con Google AI Studio basta una única `GEMINI_API_KEY` gratuita para reproducir la solución completa en cualquier máquina o en Docker, sin descargar varios GB de pesos.
  2. **Vigencia, cuota y latencia en el tier gratuito:** a diferencia de modelos anteriores retirados para nuevas keys (`gemini-2.5-flash`) o variantes `pro` con límites de frecuencia más estrictos y mayor latencia, `gemini-3.5-flash-lite` es el modelo recomendado vigente en el tier gratuito y permite ejecutar las 10 llamadas del cierre completo en frío en ~40 segundos.
  3. **Multimodalidad + *structured outputs* nativos:** en una sola API cubre visión sobre imágenes (los 6 PDFs escaneados renderizados a PNG 180 DPI + la foto `.jpg`, extraídos con `dif=0.00`), respuestas JSON validadas contra esquemas Pydantic y redacción ejecutiva en español.
  4. **Modelo liviano respaldado por guardrails en Python:** la especialización multi-agente se logra por diseño (cada skill tiene su propio rol, *system prompt*, contexto acotado y esquema de salida), mientras toda la aritmética y las validaciones corren de forma determinista en Python con `Decimal`; eso hace innecesario un modelo pesado/costoso y maximiza velocidad y confiabilidad.
- **Cliente LLM agnóstico y degradación controlada (`src/conciliacion/llm.py`):** `LLMClient` usa el SDK oficial `google-genai` con salidas estructuradas en JSON, soporte multimodal y reintentos con *backoff* exponencial ante límites de frecuencia (`429`/`503`).
- **Modo determinista sin API key (`llm.enabled == False`):** si no hay `GEMINI_API_KEY` (o se ejecuta con `LLM_PROVIDER=none`), `LLMClient` no realiza llamadas remotas y el pipeline completa todo el cierre mediante *fallbacks* controlados: `libro_compras` y `banco_retenciones` corren sin cambios; `facturas` procesa los 58 PDFs digitales y registra `PENDIENTE_VISION_LLM` para los 7 escaneos/foto (salvo que ya estén en `.cache/`); `conciliacion_compras` calcula todos los ajustes fiscales y usa `diferencias_detalle` como explicación; `conciliacion_pagos` resuelve los pagos agrupados y cheques mediante su fallback determinista exacto; y `reporte_auditor` genera el mismo Excel de 6 hojas (con las 846 fórmulas y caché `<v>`) usando la plantilla de Resumen Ejecutivo determinista.
- **Caché local por hash de entradas (`.cache/`, centralizada en `BaseSkill`):** las 4 *skills* que usan LLM heredan `_hash_payload()`, `_cargar_cache()` y `_guardar_cache()` desde `src/conciliacion/skills/base.py` y persisten sus salidas en `.cache/*.json` (ignorada en Git) bajo una clave `SHA-256` de los datos de entrada (bytes del archivo en visión o JSON del payload en compras, pagos y resumen). Si cambia cualquier comprobante o dato de entrada, el hash se invalida y se regenera automáticamente. Se implementó para ahorrar cuota del tier gratuito, reducir re-ejecuciones de ~40 s a ~1 s, evitar fallos por picos `429`/`503` y garantizar resultados reproducibles al iterar o correr tests.
- **Privacidad, minimización de datos y paso a producción:** por diseño, ni el extracto bancario completo ni el Libro IVA Compras completo (padrón con Alias CBU, 63 filas y pendientes de octubre) salen jamás a la API — `LibroComprasSkill`, `BancoRetencionesSkill`, los cruces aritméticos y 77/84 pagos corren 100% en Python local, enviando al LLM únicamente los 7 archivos escaneados/foto, los 15 ítems con anomalías de compras, los 7 pagos ambiguos y los totales agregados (siempre validados por guardrails en Python). En este ejercicio los datos son ficticios y el tier gratuito facilita la reproducibilidad; para clientes reales de un estudio contable (secreto profesional, datos fiscales/comerciales sensibles y Ley 25.326), la arquitectura agnóstica de `llm.py` permite migrar sin tocar las *skills* a una API empresarial con *Zero Data Retention* / DPA (Vertex AI, Azure OpenAI, Bedrock) o un modelo local *on-premise* (cubriendo tanto JSONs como imágenes de facturas), sumando seudonimización de CUITs/razones sociales en los payloads de texto.
- **Stack minimalista sin `pandas` ni OCR local:**
  - *Sin `pandas`:* se lee y escribe directamente con `openpyxl` hacia modelos Pydantic para mantener exactitud en `Decimal` (evitando `float64`), controlar planillas no tabulares (cortes de página, subtotales y líneas cortadas), escribir fórmulas vivas con formato contable y mantener livianos `.venv` y Docker.
  - *Sin OCR local:* se evitó instalar binarios/modelos pesados de OCR clásico (Tesseract/EasyOCR, frágiles en escaneos y fotos) aprovechando directamente la visión multimodal de Gemini hacia JSON tipado con Pydantic y caché local (`.cache/facturas_vision.json`).

#### Cómo cambiar de modelo o proveedor LLM
Ninguna de las 6 *skills* importa el SDK de `google-genai` directamente: todas interactúan únicamente con la interfaz de `LLMClient` (`enabled`, `generate_text` y `extract_structured`). Por eso, cambiar de modelo o proveedor no requiere modificar ninguna skill:
1. **Cambiar a otro modelo dentro de Gemini** (ej. `gemini-3.5-flash` o `gemini-2.5-pro`): no requiere cambios de código; basta con actualizar `LLM_MODEL` en `.env` (o pasar la variable de entorno al ejecutar). Si se quiere cambiar el valor por defecto del proyecto, se edita en `src/conciliacion/config.py`, `.env.example` y `docker-compose.yml`.
2. **Cambiar a otro proveedor** (ej. OpenAI, Anthropic u Ollama local): solo requiere ajustar 3 archivos:
   - `pyproject.toml`: agregar el SDK del proveedor elegido (ej. `openai`, `anthropic` o cliente HTTP para Ollama).
   - `src/conciliacion/config.py` (junto con `.env.example` y `docker-compose.yml`): incorporar la variable de entorno de credenciales o URL del proveedor (ej. `OPENAI_API_KEY`, `ANTHROPIC_API_KEY` u `OLLAMA_BASE_URL`).
   - `src/conciliacion/llm.py`: implementar la rama del nuevo `llm_provider` en `_init_client()`, `generate_text()` y `extract_structured()` manteniendo la misma firma (texto libre, JSON validado contra un esquema Pydantic y adjunto de imagen en `file_bytes` / `mime_type`).
3. **Requisitos y caché al cambiar de modelo:**
   - El modelo elegido debe soportar **visión multimodal** (para leer los 6 PDFs escaneados convertidos a PNG y la foto `.jpg` en `FacturasSkill`) y **salidas JSON estructuradas**.
   - Para forzar que el nuevo modelo regenere todas las salidas IA en lugar de reutilizar las anteriores, eliminar la carpeta local `.cache/` antes de ejecutar.

#### Resumen de las 4 etapas del pipeline (`ORDEN_FASES`)
Cada *skill* declara en qué etapa corre y de quién depende, y el Orquestador las ejecuta en orden:
1. **`ingesta`** (`facturas`, `libro_compras`, `banco_retenciones`): lee, limpia y unifica todos los archivos de entrada en un formato común.
2. **`conciliacion_compras`** (`conciliacion_compras`): compara el Libro IVA Compras contra las facturas recibidas, calcula ajustes fiscales y genera diagnósticos para las anomalías.
3. **`conciliacion_pagos`** (`conciliacion_pagos`): arma las facturas exigibles (descontando notas de crédito y retenciones), las cruza contra los pagos del banco y calcula saldos al `30/11` y `31/12`.
4. **`auditoria_reporte`** (control de invariantes + `reporte_auditor`): verifica que no falte ni sobre ningún pago, redacta el Resumen Ejecutivo y genera el Excel final.

### 2. Fase de ingesta: limpieza y normalización

Como los datos vienen en formatos muy distintos (Excel con subtotales, PDFs de 3 sistemas diferentes, escaneos, una foto y un CSV con otra codificación), el primer paso fue unificar todo en `parsing.py` (CUITs con guiones, números de factura a 4-8 dígitos, importes en formato argentino y anglosajón a `Decimal`, y detección de fechas invertidas en formato `MM/DD/YYYY`).

- **Libro de Compras (`libro_compras.py`):** lee las 4 hojas en orden (`Proveedores`, `Cotizaciones`, `Pendientes Octubre` y `Noviembre`). En `Pendientes Octubre` calcula `total - pagado` cuando la fórmula del Excel viene sin valor guardado. En `Noviembre` (63 filas) ignora los subtotales, completa un CUIT faltante buscando por nombre en el padrón y controla que cada fila sume bien. Para validar CUITs se cruza contra el padrón de `Proveedores` en vez de usar el dígito verificador de AFIP (Módulo 11), porque los datos de la prueba son ficticios y el Módulo 11 daba falsos positivos; así se detectan errores reales de carga (como el dígito mal tipeado de *Laboratorio Calidad Austral*).
- **Banco y Retenciones (`banco_retenciones.py`):** limpia los movimientos de Cuenta Corriente ARS filtrando los cortes de página y encabezados, y los de de Caja de Ahorro USD, verificando fila por fila que el saldo acumulado cierre sin diferencias. Clasifica los gastos e impuestos bancarios (Ley 25.413, SIRCREB, comisiones, VEPs, sueldos) y reconoce al proveedor en cada transferencia por CUIT, Alias CBU o coincidencia aproximada de nombre (expandiendo abreviaturas como `DISTRIB.` o `MANT.`). También anula el par débito/devolución de la transferencia rechazada por CBU inexistente y carga las retenciones del CSV, avisando cuando faltan comprobantes asociados.
- **Facturas (`facturas.py`):** procesa los archivos de `data/facturas/` y termina con los comprobantes fiscales reales y únicos
  - Captura sin romperse el PDF corrupto (`Factura A 0004-00022981.pdf`) y descarta el remito (`FIR_23502.pdf`, no válido como factura).
  - Lee los 58 PDFs digitales contemplando las 3 plantillas presentes (AFIP estándar con varias alícuotas de IVA, formato ERP en inglés y formato simple). Agrupa páginas por número de factura para separar PDFs con 2 facturas juntas (`transportes_andinos_nov.pdf`) y tolerar hojas invertidas, además de descartar duplicados físicos y avisar si una factura vino a otro CUIT o con error de suma interno (los `$100` de `servicios_fact_8951.pdf`). En Factura B no discrimina IVA porque un Responsable Inscripto no puede computarlo como crédito fiscal.
  - Para los 6 PDFs escaneados y la foto `.jpg`, convierte la página a PNG (180 DPI) y usa Gemini Vision con salida validada, logrando `0,00` de diferencia en los 7 archivos.

### 3. Fase de conciliación

- **Compras vs. Comprobantes (`conciliacion_compras.py`):** primero aísla filas repetidas dentro del propio Libro (como el duplicado de *Alquileres Ind. Oeste*) con ajuste negativo total. Luego cruza Libro contra PDFs en dos niveles: primero exacto por clave, y después aproximado para atrapar errores de tipeo en el Punto de Venta o el CUIT (*Transportes del Litoral* y *Laboratorio Calidad Austral*). Compara columna por columna cada par (detectando IVA indebido en Factura B, el error de `$360.000`, percepciones omitidas, redondeos y conversiones USD/EUR), clasifica lo que quedó suelto (factura omitida de *Limpieza Total*, 2 facturas sin respaldo válido, 1 de otro receptor y 1 de diciembre) y manda solo los **15 ítems con anomalías** a Gemini para redactar el diagnóstico contable.
- **Pagos y Pendientes (`conciliacion_pagos.py`):** reúne los **92 comprobantes exigibles** (32 pendientes de octubre + compras válidas de noviembre + factura de diciembre con saldo `0` al `30/11`), aplica las 4 Notas de Crédito y las 8 retenciones (las 2 sin número de factura se asocian por coincidencia única entre Base Imponible y Neto Gravado del mismo proveedor). Luego cruza los 84 pagos efectivos en dos pasadas:
  1. **Pasada determinista (77/84 pagos):** asigna por referencia explícita, coincidencia única de proveedor e importe (incluyendo pagos en USD, pago de factura en EUR desde pesos, parciales y redondeos ≤ `$1`), y detecta el pago duplicado a *Mant. Edilicio Sur* (`$1.482.310,55`) y el saldo a favor de *Envases Litoral* (`$537.611,37` por NC posterior al pago).
  2. **Pasada con IA + control aritmético (7 pagos restantes):** Gemini resuelve los 3 pagos agrupados de varias facturas y los 2 cheques sin beneficiario identificables por importe y fecha, dejando sin match los 2 pagos sin factura asociada. Ninguna propuesta de la IA se acepta sin pasar antes por una validación aritmética estricta en Python (y si no hay API key, un fallback determinista resuelve los mismos casos).
  Por último, separa pagos de noviembre vs. diciembre (corte `30/11` vs `31/12`) y calcula la diferencia de cambio en pesos de los pagos en USD.
- **Control global antes del reporte (`orchestrator.py`):** antes de armar el Excel, el Orquestador hace una auditoría independiente sobre los 84 pagos efectivos para garantizar que ninguna operación bancaria esté aplicada de más y que no haya quedado ningún pago "perdido".

### 4. Diseño del Excel final (`reporte_auditor.py`, `excel_styles.py` y `excel_cache.py`)

El entregable `salida/conciliacion_noviembre_2026.xlsx` se pensó para el trabajo diario de un contador, con **6 hojas vinculadas por fórmulas vivas** (`SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`) y sin mezclar nunca monedas (`ARS`, `USD` y `EUR` siempre por separado):

1. **`Resumen Ejecutivo`:** cuadre del Libro IVA original vs. ajustes para `F.2002`, distribución de estados, deuda por moneda al `30/11` y `31/12`, y el Resumen Ejecutivo redactado por IA.
2. **`Compras vs Comprobantes`:** los 66 ítems ordenados con las anomalías arriba, ajustes por columna y diagnóstico contable.
3. **`Pagos y Pendientes`:** los 92 comprobantes exigibles con fórmulas por fila, método de cruce (`determinista` o `agente_llm`), operaciones bancarias y diferencia de cambio.
4. **`Cta Cte por Proveedor`:** los 30 proveedores consolidados dinámicamente desde `Pagos y Pendientes`.
5. **`Hallazgos y Banco`:** las 34 alertas ordenadas por severidad, pagos no identificados, transferencia rechazada y resumen de gastos/impuestos bancarios.
6. **`Retenciones y Bitácora`:** las 8 retenciones practicadas y el registro paso a paso de lo que ejecutó cada skill.

Dos detalles prácticos que resolvimos sobre el Excel:
- **Que se vea bien también desde el celular (`excel_cache.py`):** `openpyxl` guarda las fórmulas pero no su resultado precalculado, así que al abrir el archivo en WhatsApp, Gmail o el celular muchas celdas aparecían en `0`. Para evitarlo sin perder las fórmulas vivas ni instalar programas pesados, un pequeño evaluador en Python calcula las **846 fórmulas** y guarda su resultado dentro del `.xlsx`.
- **Control automático sobre la redacción IA:** como un modelo liviano puede alterar un dígito al redactar texto libre, todos los totales se envían ya formateados y alineados con las tablas, y antes de escribir el resumen en el Excel Python verifica que cada importe mencionado exista en los datos auditados; si detecta cualquier desvío, usa automáticamente el resumen determinista exacto.

## Uso de IA para programar

- Se utilizó el asistente de programación (Antigravity CLI) de forma iterativa y guiada durante todo el desarrollo:
  - **Análisis del dominio:** Consulta de conceptos contables e impositivos argentinos (Responsable Inscripto, IVA discriminado, Factura B/C, retenciones Ganancias RG 830 / IIBB, percepciones, SIRCREB, Ley 25.413, clearing de cheques, diferencia de cambio y corte mensual).
  - **Diseño de arquitectura y elección de stack:** brainstorming de frameworks/librerías, definición de la arquitectura híbrida (Orquestador + 6 *skills* con Pydantic v2 y aritmética determinista en `Decimal`) y selección de un único modelo gratuito multimodal (`gemini-3.5-flash-lite`)
  - **Implementación y depuración paso a paso:** diseño de la estructura, planificación, generación de bocetos y refinamiento de las 6 *skills* (`facturas`, `libro_compras`, `banco_retenciones`, `conciliacion_compras`, `conciliacion_pagos`, `reporte_auditor`), las utilidades de normalización (`parsing.py`), el orquestador (`orchestrator.py`), la verificación de invariantes y la corrección de casos borde detectados en ejecución real (fórmulas sin caché en `Pendientes Octubre`, PDFs multicomprobante, PDF corrupto, remito `COD. 91` y renderizado PNG 180 DPI para Vision LLM). Además de asegurarse a través de `excel_cache` que los valores sean visibles desde aquellos dispositivos y medios que no calculan las fórmulas.
  - **Control de calidad y testing:** escritura de la suite automatizada en `pytest` e inspección visual y de fórmulas del Excel generado en `salida/conciliacion_noviembre_2026.xlsx`. Constante refactorización de las skills para asegurar código limpio y de calidad
  - **Documentación continua:** creación de una skill local del workspace (`.agents/skills/documentar-decisiones/SKILL.md`) para mantener actualizado `DECISIONES.md` a medida que evolucionaba el código.
