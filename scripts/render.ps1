# pptx の各スライドを PowerPoint (COM) で PNG に書き出す（目視確認用）
# 使い方: powershell -ExecutionPolicy Bypass -File render.ps1 -Pptx out.pptx [-OutDir dir] [-Width 2400]
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [string]$OutDir,
    [int]$Width = 2400
)
$ErrorActionPreference = 'Stop'
$full = (Resolve-Path -LiteralPath $Pptx).Path
if (-not $OutDir) { $OutDir = [System.IO.Path]::ChangeExtension($full, $null).TrimEnd('.') + '_png' }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$outFull = (Resolve-Path -LiteralPath $OutDir).Path

$app = New-Object -ComObject PowerPoint.Application
# 利用者が既に PowerPoint を開いている場合は、終了させないようにする
$wasOpen = $app.Presentations.Count -gt 0
try {
    # ReadOnly, Untitled, WithWindow=false
    $pres = $app.Presentations.Open($full, -1, 0, 0)
    $ratio = $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth
    $height = [int]($Width * $ratio)
    $i = 1
    foreach ($s in $pres.Slides) {
        $path = Join-Path $outFull ("slide{0}.png" -f $i)
        $s.Export($path, 'PNG', $Width, $height)
        Write-Output $path
        $i++
    }
    $pres.Close()
}
finally {
    if (-not $wasOpen) { $app.Quit() }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
