param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath
)

$ErrorActionPreference = 'Stop'
$excel = $null
$workbook = $null

$formula = '=IF(COUNT($H$15:$H$19)=0,"",ROUND(SUM($L$15:$L$614)/12,2))'

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false

    $workbook = $excel.Workbooks.Open($WorkbookPath, 0, $false)
    $sheet = $workbook.Worksheets.Item(1)

    for ($row = 15; $row -le 19; $row++) {
        $sheet.Range("H$row").Formula = "=IF(D$row="""","""",DATE(VALUE(LEFT(D$row,4)),VALUE(MID(D$row,6,2)),1))"
        $sheet.Range("I$row").Formula = "=IF(D$row="""","""",DATE(VALUE(MID(D$row,FIND(""~"",D$row)+2,4)),VALUE(RIGHT(TRIM(D$row),2)),1))"
    }

    for ($row = 15; $row -le 614; $row++) {
        $sequence = $row - 14
        $sheet.Range("K$row").Formula = "=IF(COUNT(`$H`$15:`$H`$19)=0,"""",IF($sequence<=DATEDIF(MIN(`$H`$15:`$H`$19),MAX(`$I`$15:`$I`$19),""m"")+1,EDATE(MIN(`$H`$15:`$H`$19),$sequence-1),""""))"
        $sheet.Range("L$row").Formula = "=IF(K$row="""","""",--(COUNTIFS(`$H`$15:`$H`$19,""<=""&K$row,`$I`$15:`$I`$19,"">=""&K$row)>0))"
    }

    $sheet.Columns('H:L').Hidden = $true
    $cell = $sheet.Range('C10')
    $cell.Formula2 = $formula
    $cell.NumberFormat = '0.00'

    $excel.CalculateFullRebuild()
    $workbook.Save()

    [PSCustomObject]@{
        Path = $WorkbookPath
        Formula = $cell.Formula2
        ExperienceYears = $cell.Value2
        ExperienceStatus = $sheet.Range('E10').Value2
        OverallStatus = $sheet.Range('E21').Value2
    } | ConvertTo-Json -Depth 3
}
finally {
    if ($workbook) {
        $workbook.Close($false)
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }
    if ($excel) {
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
