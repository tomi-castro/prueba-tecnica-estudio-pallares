# Conciliación Mensual — Distribuidora Andina S.A. (Noviembre 2026) (Ver también DECISIONES.md)

Sistema de agentes (**Orquestador + Skills**) en Python para automatizar el cierre mensual de compras y pagos a proveedores de **Distribuidora Andina S.A.** (`CUIT 30-63380612-9`), generando un entregable Excel listo para revisión contable y presentación del Libro IVA Digital / F.2002.

## Ejecución en un solo comando

### Configuración previa (opcional para modo IA)
El sistema usa **Gemini (`gemini-3.5-flash-lite`)** para lectura multimodal de comprobantes escaneados/fotos, resolución de pagos ambiguos y redacción del resumen ejecutivo. Copiá el archivo de ejemplo y completá tu API key gratuita de Google AI Studio:

```bash
cp .env.example .env
```

*(Si no configurás `GEMINI_API_KEY` —o corrés con `LLM_PROVIDER=none`—, el pipeline funciona igualmente en **modo determinista** sin llamadas externas.)*

### Opción A — Con Docker (sin instalar Python ni dependencias)
```bash
docker compose up --build
```

### Opción B — Local en un solo comando (Linux / macOS)
```bash
./run.sh
```

### Opción C — Instalación manual y tests
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
conciliar
pytest -v
```

En todos los casos el entregable se genera en **`salida/conciliacion_noviembre_2026.xlsx`**.

## Qué incluye el sistema

El orquestador (`src/conciliacion/orchestrator.py`) coordina **6 skills** en 4 etapas (`ingesta` → `conciliacion_compras` → `conciliacion_pagos` → `auditoria_reporte`) sobre un estado compartido en Pydantic v2 con aritmética exacta en `Decimal`:

1. **`facturas`**: extrae y normaliza los 66 archivos de `data/facturas/` (3 plantillas PDF digitales + Gemini Vision para escaneos y fotos, separación de multicomprobante, descarte de remitos y control de duplicados/corruptos).
2. **`libro_compras`**: limpia y valida las 4 hojas de `data/libro_compras.xlsx` (`Proveedores`, `Cotizaciones`, `Pendientes Octubre` y `Noviembre`).
3. **`banco_retenciones`**: limpia el extracto bancario (`Cuenta Corriente ARS` y `Caja de Ahorro USD`), anula transferencias rechazadas y carga `retenciones_practicadas.csv`.
4. **`conciliacion_compras`**: cruza Libro vs. comprobantes en dos niveles (exacto y aproximado), calcula ajustes fiscales por columna y genera diagnósticos IA para las anomalías.
5. **`conciliacion_pagos`**: aplica notas de crédito y retenciones, cruza contra los 84 pagos efectivos en dos pasadas (reglas deterministas + agente LLM con validación aritmética), calcula cortes `30/11` vs. `31/12` y diferencia de cambio USD.
6. **`reporte_auditor`**: verifica invariantes globales, redacta el Resumen Ejecutivo bajo guardrail numérico y genera el Excel de **6 hojas con 846 fórmulas vivas y valores cacheados** (para visualizarse también en celular/web sin perder fórmulas).

## Estructura del repositorio

```text
├── data/                       # Datos de entrada (facturas, libro de compras, banco, retenciones)
├── salida/                     # Excel final: conciliacion_noviembre_2026.xlsx
├── src/conciliacion/           # Orquestador, modelos, cliente LLM, utilidades y 6 skills
├── tests/                      # Suite de pruebas automatizadas (pytest)
├── Dockerfile                  # Imagen lista para ejecución reproducible
├── docker-compose.yml          # Ejecución en un comando sin root
├── run.sh                      # Ejecución local en un comando
└── DECISIONES.md               # Decisiones de arquitectura, criterios contables y uso de IA
```

Para el detalle completo de arquitectura, criterios contables, privacidad y uso de IA durante el desarrollo, ver **[DECISIONES.md](DECISIONES.md)**.
