param([string]$Path)
# Excel ile dosyayi acar, Tekrarlar sayfasindaki Veri Tablolarini (Range.Table) olusturur,
# tum formulleri hesaplatir ve kaydeder. Hesap modu "veri tablolari disinda otomatik" olarak birakilir.
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    $xl.Calculation = 2   # xlCalculationSemiautomatic
    $ws = $wb.Worksheets.Item("Tekrarlar")
    $cIn = $ws.Range("C4"); $xIn = $ws.Range("C5")
    $missing = [System.Type]::Missing
    $ws.Range("B9:H39").Table($missing, $xIn) | Out-Null          # tek yonlu: satir = tohum
    foreach ($rng in "B49:G79", "I49:N79", "P49:U79") {
        $ws.Range($rng).Table($cIn, $xIn) | Out-Null               # iki yonlu: sutun = c, satir = tohum
    }
    $t0 = Get-Date
    $xl.CalculateFull()
    "hesap suresi: {0:N1} sn" -f ((Get-Date) - $t0).TotalSeconds
    $wb.Worksheets.Item(1).Activate()
    $wb.Save()
    $wb.Close($false)
    "recalc ok"
} finally {

    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
