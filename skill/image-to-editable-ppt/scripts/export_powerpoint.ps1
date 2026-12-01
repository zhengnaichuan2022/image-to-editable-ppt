[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$OutputDirectory,
    [ValidateRange(320, 10000)][int]$Width = 2400
)
$ErrorActionPreference = 'Stop'
$deckPath = (Resolve-Path -LiteralPath $Path).Path
if ([IO.Path]::GetExtension($deckPath) -ne '.pptx') { throw 'Expected a .pptx file.' }
if (-not $OutputDirectory) {
    $OutputDirectory = Join-Path ([IO.Path]::GetDirectoryName($deckPath)) ([IO.Path]::GetFileNameWithoutExtension($deckPath) + '_preview')
}
[void](New-Item -ItemType Directory -Path $OutputDirectory -Force)
$previewPath = (Resolve-Path -LiteralPath $OutputDirectory).Path
$hadPowerPoint = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$pptApp = $null
$deck = $null
try {
    $pptApp = New-Object -ComObject PowerPoint.Application
    $deck = $pptApp.Presentations.Open($deckPath, -1, 0, 0)
    $height = [Math]::Max(1, [int][Math]::Round($Width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth))
    $exports = @()
    for ($index = 1; $index -le $deck.Slides.Count; $index++) {
        $slide = $null
        try {
            $slide = $deck.Slides.Item($index)
            $pngPath = Join-Path $previewPath ('slide-{0:D3}.png' -f $index)
            $slide.Export($pngPath, 'PNG', $Width, $height)
            $exports += [pscustomobject]@{slide = $index; path = $pngPath; width = $Width; height = $height}
            Write-Output ('Rendered slide {0}: {1}' -f $index, $pngPath)
        }
        finally {
            if ($null -ne $slide) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide) }
        }
    }
    $exports | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath (Join-Path $previewPath 'render-report.json') -Encoding UTF8
}
finally {
    if ($null -ne $deck) {
        try { $deck.Close() }
        finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
    }
    if ($null -ne $pptApp) {
        try { if (-not $hadPowerPoint) { $pptApp.Quit() } }
        finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pptApp) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
