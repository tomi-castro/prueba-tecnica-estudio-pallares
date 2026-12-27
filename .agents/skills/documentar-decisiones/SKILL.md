---
name: documentar-decisiones
description: >-
  Use this skill whenever code, configuration, dependencies, or architecture
  files in this repository are created, modified, or deleted. Keeps DECISIONES.md
  up to date with what was changed, why it was decided, how to run the solution,
  and how AI was used during development.
---

# Documentar cambios y decisiones en DECISIONES.md

Cada vez que realices cambios en el código, la configuración o las dependencias del
proyecto, actualizá `DECISIONES.md` en la raíz del repositorio antes de dar por
terminado tu turno.

## Principios

1. **Mantener la estructura pedida en el repositorio:** respetar las tres secciones
   principales de `DECISIONES.md`:
   - `## Cómo correrlo`
   - `## Decisiones` (con subsecciones de arquitectura/criterios y `### Registro de cambios`)
   - `## Uso de IA para programar`
2. **Claridad para el evaluador:** escribir en español conciso, explicando **qué se cambió**,
   **en qué archivos** y **por qué** (decisiones técnicas y contables), evitando volcar
   diffs crudos o ruido innecesario.
3. **Actualizar en lugar de duplicar:** si un cambio modifica cómo se instala o ejecuta la
   solución, actualizar directamente `## Cómo correrlo`; si redefine una decisión previa,
   actualizar el criterio vigente además de registrar el cambio en `### Registro de cambios`.
4. **Seguridad:** nunca incluir API keys, credenciales ni datos sensibles en `DECISIONES.md`.

## Procedimiento después de editar código

1. Revisá qué archivos creaste, modificaste o eliminaste en el turno actual.
2. Leé `DECISIONES.md` para mantener coherencia con el contenido existente.
3. Actualizá las secciones correspondientes:
   - **`## Cómo correrlo`**: requisitos, instalación de dependencias, `.env` y el comando único de ejecución si cambió.
   - **`## Decisiones`**: arquitectura, librerías, supuestos contables y una entrada nueva en `### Registro de cambios` con el formato:
     ```markdown
     - **<Módulo / Hito>:** breve descripción de qué se cambió, archivos principales y motivo.
     ```
   - **`## Uso de IA para programar`**: cómo y para qué se usó IA en esa iteración (sin repetir lo ya dicho si no hubo cambios nuevos).
4. Verificá que `DECISIONES.md` quede bien formateado en Markdown y sin placeholders comentados (`<!-- ... -->`).
