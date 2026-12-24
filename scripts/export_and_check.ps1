param(
    [Parameter(Mandatory = $true)][string]$DocxPath,
    [string]$PdfPath = ""
)

$ErrorActionPreference = "Stop"
$docx = (Resolve-Path -LiteralPath $DocxPath).Path
if ([string]::IsNullOrWhiteSpace($PdfPath)) {
    $PdfPath = [System.IO.Path]::ChangeExtension($docx, ".pdf")
}

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($docx, $false, $true)
    $doc.Repaginate()
    $pages = [int]$doc.ComputeStatistics(2)  # wdStatisticPages
    $doc.ExportAsFixedFormat($PdfPath, 17)   # wdFormatPDF
    [pscustomobject]@{
        ok     = ($pages -eq 1)
        pages  = $pages
        docx   = $docx
        pdf    = $PdfPath
        error  = $null
    } | ConvertTo-Json -Compress
}
catch {
    [pscustomobject]@{
        ok     = $false
        pages  = $null
        docx   = $docx
        pdf    = $null
        error  = $_.Exception.Message
    } | ConvertTo-Json -Compress
    exit 2
}
finally {
    if ($doc -ne $null) { try { $doc.Close($false) } catch {} }
    if ($word -ne $null) { try { $word.Quit() } catch {} }
}
