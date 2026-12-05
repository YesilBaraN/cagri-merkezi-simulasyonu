param([string]$Path, [string]$OutDir)
# Calisma kitabindaki tum grafikleri PNG olarak disari aktarir (gorsel kontrol icin).
New-Item -ItemType Directory -Force $OutDir | Out-Null
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path, 0, $true)
    foreach ($ws in $wb.Worksheets) {
        $i = 0
        foreach ($co in $ws.ChartObjects()) {
            $i++
            $f = Join-Path $OutDir ("{0}_{1}.png" -f $ws.Name, $i)
            $co.Chart.Export($f) | Out-Null
            $f
        }
    }
    $wb.Close($false)
} finally {
    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
