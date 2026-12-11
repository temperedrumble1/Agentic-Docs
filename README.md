# Agentic-Docs (nombre provisional)

Herramienta independiente para generar reportes técnicos de calidad desde un solo archivo Markdown:
**DOCX** (python-docx, con campos de Word reales) y **PDF** (pandoc + pandoc-crossref + Typst). Es el hermano de `Agentic-CAD`.

Capacidades (v1): portada sobria, índice de contenido y de tablas/figuras, títulos con numeración multinivel (anexos sin numerar con `{-}`),
tablas de tres líneas con cabecera repetida, figuras y tablas con leyenda numerada (campos SEQ en Word), ecuaciones LaTeX
convertidas a OMML editable y numeradas, referencias cruzadas `[@fig:x]`, secciones apaisadas, encabezado/pie con página,
validación del resultado (restos de maquetación, términos vedados y render a PNG). Bibliografía APA/IEEE: **no incluida** (ver limitaciones).

## Instalación (Windows)
```powershell
cd C:\Proyectos\Agentic-Docs
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
```
Se necesitan `pandoc.exe`, `pandoc-crossref.exe` (misma versión que pandoc) y `typst.exe`. No vienen en el repositorio:
descárgalos de sus releases oficiales ([pandoc](https://github.com/jgm/pandoc/releases),
[pandoc-crossref](https://github.com/lierdakil/pandoc-crossref/releases), [typst](https://github.com/typst/typst/releases))
o con `winget install JohnMacFarlane.Pandoc Typst.Typst`. Se buscan en este orden: variables de entorno
`AGENTIC_DOCS_PANDOC`, `AGENTIC_DOCS_CROSSREF`, `AGENTIC_DOCS_TYPST`; luego la carpeta `AGENTIC_DOCS_BIN` (por defecto `bin\`); luego el PATH.
Versiones probadas: pandoc 3.14, pandoc-crossref 0.3.26, Typst 0.15.1.
La fuente `Times New Roman` debe existir en el sistema (Windows la trae). Opcional: Word para `scripts\docx_a_pdf_word.ps1`.

## Uso por línea de comandos
```powershell
.venv\Scripts\python -I -B agentic_docs\construir.py MI_REPORTE.md                 # DOCX y PDF junto al .md
.venv\Scripts\python -I -B agentic_docs\construir.py MI_REPORTE.md --solo-docx --encabezado "Mi curso | Informe" --autor "Equipo 1"
.venv\Scripts\python -I -B agentic_docs\construir.py MI_REPORTE.md --salida-dir salida --simbolos
.venv\Scripts\python -I -B agentic_docs\verificar.py salida\MI_REPORTE.pdf --docx salida\MI_REPORTE.docx --png-dir salida\png --vedados "TODO,pendiente"
powershell -ExecutionPolicy Bypass -File scripts\docx_a_pdf_word.ps1 -Docx salida\MI_REPORTE.docx   # referencia fiel de Word (opcional)
```
`--simbolos` convierte `Q_1`, `h_f` sueltos en matemática. Las rutas de figuras del `.md` son relativas al propio `.md`.

## Uso desde un agente
Lee `AGENTS.md`. Resumen: escribe el `.md` con las convenciones de abajo, ejecuta `construir.py`, ejecuta `verificar.py`, mira los PNG
y corrige hasta que quede limpio. Revisa siempre los dos formatos (DOCX y PDF fallan distinto).

## Convenciones del Markdown
Ver `ejemplos\ejemplo_minimo.md`: portada = líneas antes del primer `## ` (título `# `, universidad, facultad, líneas centradas, lista `- integrante`, docente/fecha);
`![pie](figuras/x.png){#fig:id}`; tabla de pipes + `Table: pie {#tbl:id}`; ecuación `$$...$$ {#eq:id}` en una línea; citar con `[@fig:id]` (el prefijo "figura/tabla/ecuación" se añade solo).

## Ejemplo mínimo
```powershell
.venv\Scripts\python -I -B agentic_docs\construir.py ejemplos\ejemplo_minimo.md --salida-dir ejemplos\salida
```
Salida de referencia en `ejemplos\salida\` (`.docx`, `.pdf`, PNG de páginas, y `ejemplo_minimo_word.pdf` exportado con Word).

## Estructura
`agentic_docs\` código (construir, verificar, estilo_docx, reporte_docx, reporte_docx_estilo, pdf_typst, mates, rutas, plano.lua, `ext\ilm_dl` plantilla Typst, `fonts\` STIX Two Math) · `bin\` ejecutables · `scripts\` Word COM · `ejemplos\`.

## Limitaciones conocidas
- Sin bibliografía automática (APA/IEEE): hoy se escribe la lista de referencias a mano como sección. Ver `CHANGELOG.md` (pendientes).
- En el DOCX los encabezados de nivel 3 (`###`) pueden verse sin número en Word; en el PDF sí llevan número.
- El PDF usa Typst; el DOCX no pasa por Typst, así que la paginación difiere entre ambos.
- Solo Windows probado. Licencias de los binarios en `bin\` (pandoc GPL, typst Apache-2.0, pandoc-crossref GPL).
