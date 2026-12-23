param(
    [Parameter(Mandatory = $true)][string]$InputPptx,
    [Parameter(Mandatory = $true)][string]$OutputDir,
    [int]$Width = 1920,
    [int]$Height = 1080
)

$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $InputPptx -PathType Leaf)) {
    throw "Missing presentation: $InputPptx"
}
if (-not (Test-Path -LiteralPath $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}
$resolvedInput = (Resolve-Path -LiteralPath $InputPptx).Path
$resolvedOutput = (Resolve-Path -LiteralPath $OutputDir).Path
$powerPoint = New-Object -ComObject PowerPoint.Application
$deck = $powerPoint.Presentations.Open($resolvedInput, -1, 0, 0)
try {
    foreach ($slide in $deck.Slides) {
        $fileName = 'slide{0:D2}.png' -f $slide.SlideIndex
        $slide.Export((Join-Path $resolvedOutput $fileName), 'PNG', $Width, $Height)
    }
    Write-Output "rendered $($deck.Slides.Count) slides to $resolvedOutput"
}
finally {
    if ($deck) {
        $deck.Close()
    }
}
