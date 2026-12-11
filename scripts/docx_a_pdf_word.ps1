# docx_a_pdf_word.ps1 - con Word (COM): exporta un .docx a PDF (referencia fiel de como lo vera Word).
# Origen: Proyecto Dinamica (reporte_pdf.ps1, receta INV-DOCX-PDF 2026-11-17) + Proyecto UNACAR (extraccion de titulos).
# Receta robusta: Visible=$false, DisplayAlerts=0, Open solo lectura, ExportAsFixedFormat(pdf, 17), Close(0) y Quit() en finally.
# No mata procesos WINWORD. Con documentos de figuras enormes, TOC.Update() puede colgarse: por eso los indices
# NO se actualizan por defecto (-ActualizarIndices los actualiza en memoria antes de exportar; -GuardarDocx ademas guarda el .docx).
# Uso: powershell -ExecutionPolicy Bypass -File docx_a_pdf_word.ps1 -Docx ruta.docx [-Pdf ruta.pdf] [-ActualizarIndices] [-GuardarDocx]
param([Parameter(Mandatory=$true)][string]$Docx, [string]$Pdf = "", [switch]$ActualizarIndices, [switch]$GuardarDocx)
$Docx = (Resolve-Path $Docx).Path
if (-not $Pdf) { $Pdf = [IO.Path]::ChangeExtension($Docx, ".pdf") }
$Pdf = [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $Pdf))
function Paso($m) { "{0:HH:mm:ss} {1}" -f (Get-Date), $m }
Paso ("WINWORD vivos antes de empezar: " + @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count)
$word = $null; $doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($Docx, $false, (-not $GuardarDocx))
    if ($ActualizarIndices) {
        foreach ($t in $doc.TablesOfContents) { $t.Update() }
        foreach ($t in $doc.TablesOfFigures) { $t.Update() }
        Paso "indices actualizados"
    }
    $doc.ExportAsFixedFormat($Pdf, 17, $false, 0, 0)
    Paso ("PDF exportado: $Pdf; paginas " + $doc.ComputeStatistics(2))
    if ($GuardarDocx) { $doc.Save(); Paso "docx guardado" }
} finally {
    if ($doc) { try { $doc.Close(0) } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
    if ($word) { try { $word.Quit() } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
}
