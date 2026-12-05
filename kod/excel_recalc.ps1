param([string]$Path)
# Excel ile dosyayi acip tum formulleri hesaplatir ve kaydeder (degerler dosyada saklanir).
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    $xl.CalculateFull()
    $wb.Save()
    $wb.Close($false)
    "recalc ok"
} finally {
    $xl.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
