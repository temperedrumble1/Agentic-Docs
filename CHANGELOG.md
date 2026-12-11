# CHANGELOG

## v1.1 (2026-12-02)
Portada con imagen opcional: una línea `![](ruta.png)` entre las líneas de la portada del .md se inserta centrada bajo el título (DOCX: `estilo_docx.cubierta(imagen=)`, `reporte_docx_estilo.preparar_markdown`; PDF: `pdf_typst.envoltura`). Solicitado por el reporte del proyecto CAD Bernabe 2026.

## v1 (2026-12-01) — aislamiento y consolidación
Base y origen de cada parte (todo copiado; los proyectos originales no se tocaron):

| Parte | Origen | Fecha del origen |
|---|---|---|
| `estilo_docx.py`, `reporte_docx_estilo.py`, `pdf_typst.py`, `reporte_docx.py`, `plano.lua`, `ext\ilm_dl`, `fonts\` | Proyecto Pereira 7to 2026, `reporte\herramienta\` (versión más reciente: rutas relativas, descarte de bloques solo-PDF en DOCX, ecuación numerada en PDF) | 2026-11-25/26 |
| Línea original del motor (estilo académico, OMML, Typst, numeración multinivel) | Proyecto Dinamica 2026, `herramienta\tools\` (misma lógica; Pereira la hereda) | 2026-11-17 a 11-24 |
| `mates.py` (delimitar símbolos con subíndice como matemática) | Proyecto Dinamica 2026, `reporte_mates.py` | 2026-11-22 |
| `scripts\docx_a_pdf_word.ps1` | Dinamica `reporte_pdf.ps1` (receta Word COM segura) + UNACAR `word_pdf.ps1` (ideas de manejo del proceso) | 2026-11-17 / 11-30 |
| `verificar.py` | Nuevo; criterios de `bitacora-oficio\references\reportes.md` (Pereira) y `verif_pdf.py` (Dinamica) | 2026-11-26 |
| `construir.py` | Nuevo; generaliza `build_reporte.py` de Pereira | 2026-12-01 |
| `bin\` pandoc 3.14, typst, pandoc-crossref | Dinamica `herramienta\ext\` | 2026-11 |

Cambios de genericidad: eliminados encabezados, autores y regex específicos de proyectos; `rutas.py` busca en `bin\` o PATH (ya no depende de `C:\Proyecto Dinamica 2026`).
No se usaron: `reporte.py` (178 KB, contenido de la hidráulica de P1), `generar_reporte_p2.py`, `generar_md_p3/p5.py`, scripts reportlab de Manrrero (`generar_informe.py`) y `hacer_informe.py` de UNACAR, por ser específicos de proyecto.

Pendientes: bibliografía APA/IEEE (pandoc `--citeproc` + CSL), portada configurable por plantilla, numeración "2.1" de `###` en DOCX, soporte LibreOffice/Linux.
