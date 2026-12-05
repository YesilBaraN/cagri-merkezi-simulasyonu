param([string]$Path, [string]$OutDir)
# Sunumdaki her slayti PNG olarak disari aktarir (gorsel kontrol icin).
New-Item -ItemType Directory -Force $OutDir | Out-Null
Get-ChildItem $OutDir -Filter "slide-*.png" | Remove-Item -Force
$pp = New-Object -ComObject PowerPoint.Application
try {
    $pres = $pp.Presentations.Open($Path, $true, $false, $false)
    $i = 0
    foreach ($s in $pres.Slides) {
        $i++
        $f = Join-Path $OutDir ("slide-{0:D2}.png" -f $i)
        $s.Export($f, "PNG", 1600, 900)
        $f
    }
    $pres.Close()
} finally {
    $pp.Quit()
}
