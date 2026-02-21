$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open('c:\Users\E103394\Desktop\Dev\DSL_DSSI_AutoEmailUpdate\Final_DSSI_DMG_List.xlsx')
foreach ($ws in $wb.Sheets) {
    Write-Host "=== Sheet: $($ws.Name) ==="
    $lastCol = $ws.UsedRange.Columns.Count
    $lastRow = $ws.UsedRange.Rows.Count
    Write-Host "Columns: $lastCol, Rows: $lastRow"
    $headers = @()
    for ($c = 1; $c -le $lastCol; $c++) { $headers += $ws.Cells(1, $c).Text }
    Write-Host ("Headers: " + ($headers -join " | "))
    Write-Host "First 5 rows:"
    for ($r = 2; $r -le [Math]::Min(6, $lastRow); $r++) {
        $row = @()
        for ($c = 1; $c -le $lastCol; $c++) { $row += $ws.Cells($r, $c).Text }
        Write-Host ($row -join " | ")
    }
}
$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
