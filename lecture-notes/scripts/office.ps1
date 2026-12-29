param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Pdf
)
$ErrorActionPreference = 'Stop'
$file = (Resolve-Path -LiteralPath $Source).ProviderPath
$dest = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Pdf)
if (Test-Path -LiteralPath $dest) { throw 'Use a new preview path' }
if ([IO.Path]::GetExtension($dest) -ne '.pdf') { throw 'Expected .pdf' }
$ext = [IO.Path]::GetExtension($file)
if ($ext -eq '.docx') {
    $app = New-Object -ComObject Word.Application
    $saveChanges = 0
    try {
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $app.AutomationSecurity = 3
        $doc = $app.Documents.Open($file, $false, $true, $false)
        try {
            $doc.Repaginate()
            $doc.ExportAsFixedFormat($dest,17,$false,0,0,1,1,0,$false,$false,1,$true,$true,$false)
        } finally { $doc.Close([ref]$saveChanges) }
    } finally {
        try { $app.Quit() } catch {
            if (-not (Test-Path -LiteralPath $dest)) { throw }
            Write-Warning 'Word closed during cleanup. Check the exported PDF.'
        }
    }
} elseif ($ext -in '.pptx','.ppt') {
    $app = New-Object -ComObject PowerPoint.Application
    try {
        $app.AutomationSecurity = 3
        $slides = $app.Presentations.Open($file, -1, 0, 0)
        try { $slides.SaveAs($dest,32) } finally { $slides.Close() }
    } finally { $app.Quit() }
} else { throw 'Expected a Word document or presentation' }
Get-Item -LiteralPath $dest | Select-Object FullName,Length

