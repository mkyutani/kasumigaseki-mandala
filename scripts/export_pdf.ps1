# Opens a PPTX in PowerPoint (read-only, never saved) and saves it as PDF. Called by to_pdf.py.
# Keep this file ASCII-only: Windows PowerShell 5 reads BOM-less files as the ANSI code page.
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$OutPath
)
$ErrorActionPreference = "Stop"
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Path, $true, $false, $false)
try {
    $pres.SaveAs($OutPath, 32)   # ppSaveAsPDF
} finally {
    $pres.Close()
}
