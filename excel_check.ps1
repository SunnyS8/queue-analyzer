$ErrorActionPreference = "Stop"
$path = Join-Path $PSScriptRoot "output\queue_report.xlsx"
$out  = Join-Path $PSScriptRoot "output\excel_check.txt"
$log = @()

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($path)
    $log += "OPEN: OK"
    $log += "SHEETS: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join " | ")

    $excel.CalculateUntilAsyncQueriesDone()

    # Сводка: значения живых формул
    $sv = $wb.Worksheets.Item("Сводка")
    for ($r = 2; $r -le $sv.UsedRange.Rows.Count; $r++) {
        $log += ("Svodka r{0}: A={1} B={2} C={3} D={4} E={5}" -f $r,
            $sv.Cells.Item($r,1).Text, $sv.Cells.Item($r,2).Text,
            $sv.Cells.Item($r,3).Text, $sv.Cells.Item($r,4).Text,
            $sv.Cells.Item($r,5).Text)
    }

    # Очередь: формат дат + первая формула
    $oq = $wb.Worksheets.Item("Очередь")
    $log += "Ochered B2.Text=" + $oq.Cells.Item(2,2).Text + " F2=" + $oq.Cells.Item(2,6).Text + " G2=" + $oq.Cells.Item(2,7).Text
    $log += "Ochered rows=" + $oq.UsedRange.Rows.Count

    # Пример: сколько флагов "ЕСТЬ ОЧЕРЕДЬ", J у строки2
    $pr = $wb.Worksheets.Item("Пример")
    $flags = 0
    $rng = $pr.Range("K2:K898")
    foreach ($c in $rng.Cells) { if ($c.Text -eq "ЕСТЬ ОЧЕРЕДЬ") { $flags++ } }
    $log += "Primer: flags=" + $flags + " I2=" + $pr.Cells.Item(2,9).Text + " J2=" + $pr.Cells.Item(2,10).Text + " K2=" + $pr.Cells.Item(2,11).Text
    $log += "Primer G2.Text=" + $pr.Cells.Item(2,7).Text
    $log += "Primer rows=" + $pr.UsedRange.Rows.Count

    # Данные: строк и формат дат
    $dd = $wb.Worksheets.Item("Данные")
    $log += "Dannye rows=" + $dd.UsedRange.Rows.Count + " G2.Text=" + $dd.Cells.Item(2,7).Text

    # Описание: первая строка
    $op = $wb.Worksheets.Item("Описание")
    $log += "Opisanie A1=" + $op.Cells.Item(1,1).Text

    $wb.Close($false)
    $log += "CLOSE: OK"
} catch {
    $log += "ERROR: " + $_.Exception.Message
} finally {
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
[System.IO.File]::WriteAllLines($out, $log, [System.Text.Encoding]::UTF8)
$log
