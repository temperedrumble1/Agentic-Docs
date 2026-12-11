# Agentic-Docs — guía para agentes (léela primero)

Genera reportes DOCX + PDF desde Markdown. Responde al usuario en español.

## Flujo obligatorio
1. Escribe/edita el `.md` (convenciones en `README.md` y `ejemplos\ejemplo_minimo.md`). Figuras en PNG junto al `.md`.
2. `.venv\Scripts\python -I -B agentic_docs\construir.py <md> [--salida-dir D]` (usa `-I -B`; nunca ejecutes Python desde una carpeta con archivos no confiables).
3. `.venv\Scripts\python -I -B agentic_docs\verificar.py <pdf> --docx <docx> --png-dir <D\png>`; abre los PNG con Read (portada, índice, una página con tabla/figura/ecuación). Código de salida 1 = hay restos.
4. Si hay Word: `scripts\docx_a_pdf_word.ps1` y revisa ese PDF también (es lo que verá el usuario en Word).
5. Antes de entregar: grep de `??`, `{#`, `[@`, `:::`, "pendiente"; cifras consistentes entre resumen, cuerpo y conclusiones; todas las figuras existen; fecha de portada correcta.

## Reglas
- Revisa DOCX **y** PDF: usan convertidores distintos. Los bloques ```` ```{=typst} ```` solo van al PDF; el DOCX los descarta.
- Ecuaciones: una sola línea `$$...$$ {#eq:id}`. Citas con `[@eq:id]` sin escribir la palabra "ecuación" (se añade sola).
- Anexos sin numerar: `## Título {-}`. Página apaisada: `.horizontal` en la figura.
- No pongas nombres de herramientas, IA ni rutas internas en el texto del entregable.
- Nunca guardes credenciales, datos de clientes o contenido de un proyecto real dentro de este repositorio; los ejemplos son anónimos.
- No borres ni sobrescribas entregables del usuario: escribe en una carpeta de salida y respalda antes de reemplazar.
- Si cambias el código de `agentic_docs\`, prueba con el ejemplo mínimo y anota el cambio en `CHANGELOG.md`.
- Word COM: nunca mates procesos WINWORD; con figuras gigantes no uses `-ActualizarIndices` sin vigilar el tiempo.

## Mantener actualizado GitHub (solo el propietario)
Este repositorio es público y está en GitHub. La copia de GitHub solo cambia cuando alguien la sube.
Cada cierto tiempo, y siempre después de cambios importantes, el propietario debe hacer commit y push para que GitHub no quede atrasado.
Antes de subir, revisa que no entren tokens, contraseñas, rutas con nombres de usuario ni datos de otros proyectos.
Un agente solo hace push si el propietario se lo pide, y nunca con `--force`. Quien no sea propietario propone sus cambios con un fork o un pull request.

## Dónde está cada cosa
`construir.py` (entrada) → `reporte_docx_estilo.py` (preparación del Markdown, portada, índice, ecuaciones) → `reporte_docx.py` (motor python-docx) + `estilo_docx.py` (estilos académicos, OMML) ; PDF: `pdf_typst.py` (pandoc → Typst, plantilla `ext\ilm_dl`).
