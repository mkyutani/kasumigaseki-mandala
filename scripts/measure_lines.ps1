# Opens the probe PPTX written by render_mandala.py (read-only, never saved) and prints,
# for each shape named "q<index>", how many lines PowerPoint actually wrapped its text into:
#   <index><TAB><lines>
# Keep this file ASCII-only: Windows PowerShell 5 reads BOM-less files as the ANSI code page.
param([Parameter(Mandatory = $true)][string]$Path)
$ErrorActionPreference = "Stop"
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Path, $true, $false, $false)
try {
    foreach ($sh in $pres.Slides.Item(1).Shapes) {
        if ($sh.Name -like "q*") {
            "{0}`t{1}" -f $sh.Name.Substring(1), $sh.TextFrame2.TextRange.Lines().Count
        }
    }
} finally {
    $pres.Close()
}
