chcp 65001 | Out-Null
$ErrorActionPreference = "Stop"
$outDir = $PSScriptRoot
$savePath = Join-Path $outDir "duck_cost.xlsx"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Add()

# ---- Sheet1: Settings ----
$ws1 = $wb.Worksheets.Item(1)
$ws1.Name = "Settings"
$ws1.Columns.Item(1).ColumnWidth = 28
$ws1.Columns.Item(2).ColumnWidth = 18
$ws1.Columns.Item(3).ColumnWidth = 20
$ws1.Columns.Item(4).ColumnWidth = 18

# Title
$c = $ws1.Range("A1")
$c.Value2 = [char]0xC624 + [char]0xB9AC + " " + [char]0xC0B0 + [char]0xC9C0 + [char]0xC6D0 + [char]0xAC00 + " " + [char]0xBD84 + [char]0xC11D + " - " + [char]0xC124 + [char]0xC815
$ws1.Range("A1:D1").MergeCells = $true
$c.Font.Size = 16; $c.Font.Bold = $true
$c.Interior.Color = 0x783C28; $c.Font.Color = 0xFFFFFF
$c.HorizontalAlignment = -4108

# Bone ratio section
$ws1.Range("A3").Value2 = [char]0x25A0 + " " + [char]0xC2E4 + [char]0xC218 + [char]0xC728 + " " + [char]0xC124 + [char]0xC815
$ws1.Range("A3").Font.Bold = $true; $ws1.Range("A3").Font.Size = 12
$ws1.Range("A3").Interior.Color = 0xF0E0D0

$ws1.Range("A4").Value2 = [char]0xD56D + [char]0xBAA9
$ws1.Range("B4").Value2 = [char]0xBE44 + [char]0xC728 + "(%)"
$ws1.Range("C4").Value2 = [char]0xCC38 + [char]0xACE0
$ws1.Range("A4:C4").Font.Bold = $true
$ws1.Range("A4:C4").Interior.Color = 0xE8D8C8

# Bone ratio
$ws1.Range("A5").Value2 = [char]0xBF08 + " " + [char]0xBE44 + [char]0xC728 + " (" + [char]0xB3C4 + [char]0xCCB4 + " " + [char]0xB300 + [char]0xBE44 + ")"
$ws1.Range("B5").Value2 = 17.5
$ws1.Range("B5").NumberFormat = "0.0"
$ws1.Range("C5").Value2 = "15~20% (Academic)"

# Net yield
$ws1.Range("A6").Value2 = [char]0xC21C + [char]0xC0B4 + " " + [char]0xC2E4 + [char]0xC218 + [char]0xC728
$ws1.Range("B6").Formula = "=100-B5"
$ws1.Range("B6").NumberFormat = "0.0"
$ws1.Range("B6").Interior.Color = 0xCCFFCC
$ws1.Range("C6").Value2 = "= 100% - bone%"

# Processing cost section
$ws1.Range("A8").Value2 = [char]0x25A0 + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + " (won/kg)"
$ws1.Range("A8").Font.Bold = $true; $ws1.Range("A8").Font.Size = 12
$ws1.Range("A8").Interior.Color = 0xF0E0D0

$ws1.Range("A9").Value2 = [char]0xD56D + [char]0xBAA9
$ws1.Range("B9").Value2 = [char]0xB2E8 + [char]0xAC00 + " (won/kg)"
$ws1.Range("A9:B9").Font.Bold = $true
$ws1.Range("A9:B9").Interior.Color = 0xE8D8C8

$costItems = @(
    @([char]0xD6C8 + [char]0xC81C + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44, 1500),
    @([char]0xC2AC + [char]0xB77C + [char]0xC774 + [char]0xC2A4 + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44, 500),
    @([char]0xD3EC + [char]0xC7A5 + [char]0xBE44, 300),
    @([char]0xC720 + [char]0xD1B5 + [char]0xBE44, 800),
    @([char]0xAE30 + [char]0xD0C0 + " " + [char]0xACBD + [char]0xBE44, 200)
)
for ($i = 0; $i -lt $costItems.Count; $i++) {
    $r = 10 + $i
    $ws1.Cells.Item($r, 1).Value2 = $costItems[$i][0]
    $ws1.Cells.Item($r, 2).Value2 = $costItems[$i][1]
    $ws1.Cells.Item($r, 2).NumberFormat = "#,##0"
}

$ws1.Range("A15").Value2 = [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + " " + [char]0xD569 + [char]0xACC4
$ws1.Range("B15").Formula = "=SUM(B10:B14)"
$ws1.Range("B15").NumberFormat = "#,##0"
$ws1.Range("A15").Font.Bold = $true; $ws1.Range("B15").Font.Bold = $true
$ws1.Range("B15").Interior.Color = 0xCCFFCC

# Product section
$ws1.Range("A17").Value2 = [char]0x25A0 + " " + [char]0xB0A9 + [char]0xD488 + [char]0xC6D0 + [char]0xAC00 + " (" + [char]0xACE0 + [char]0xC815 + ")"
$ws1.Range("A17").Font.Bold = $true; $ws1.Range("A17").Font.Size = 12
$ws1.Range("A17").Interior.Color = 0xF0E0D0

$ws1.Range("A18").Value2 = [char]0xC0C1 + [char]0xD488 + [char]0xBA85
$ws1.Range("B18").Value2 = [char]0xC911 + [char]0xB7C9 + "(g)"
$ws1.Range("C18").Value2 = [char]0xC6D0 + [char]0xAC00 + "(" + [char]0xD604 + [char]0xC7AC + ")"
$ws1.Range("D18").Value2 = [char]0xC6D0 + [char]0xAC00 + "(" + [char]0xD589 + [char]0xC0AC + ")"
$ws1.Range("A18:D18").Font.Bold = $true
$ws1.Range("A18:D18").Interior.Color = 0xE8D8C8

$prods = @(
    @("(" + [char]0xD338 + [char]0xB355 + ")" + [char]0xC2A4 + [char]0xBAA8 + [char]0xD06C + [char]0xD6C8 + [char]0xC81C + [char]0xC624 + [char]0xB9AC, 500, 7650, 6500),
    @("(" + [char]0xD338 + [char]0xB355 + ")" + [char]0xB2E4 + [char]0xD5A5 + [char]0xD6C8 + [char]0xC81C + [char]0xC624 + [char]0xB9AC + [char]0xC2AC + [char]0xB77C + [char]0xC774 + [char]0xC2A4, 600, 9700, 7800),
    @([char]0xB2E4 + [char]0xD5A5 + [char]0xD6C8 + [char]0xC81C + [char]0xC2AC + [char]0xB77C + [char]0xC774 + [char]0xC2A4, 540, 8850, 0),
    @([char]0xB2E4 + [char]0xD5A5 + [char]0xD6C8 + [char]0xC81C + [char]0xC624 + [char]0xB9AC, 400, 6000, 0),
    @([char]0xAD11 + [char]0xB3D9 + [char]0xC2DD + " " + [char]0xD6C8 + [char]0xC81C + [char]0xC624 + [char]0xB9AC, 600, 10900, 0)
)
for ($i = 0; $i -lt $prods.Count; $i++) {
    $r = 19 + $i
    $ws1.Cells.Item($r, 1).Value2 = $prods[$i][0]
    $ws1.Cells.Item($r, 2).Value2 = $prods[$i][1]
    $ws1.Cells.Item($r, 2).NumberFormat = "#,##0"
    $ws1.Cells.Item($r, 3).Value2 = $prods[$i][2]
    $ws1.Cells.Item($r, 3).NumberFormat = "#,##0"
    if ($prods[$i][3] -gt 0) {
        $ws1.Cells.Item($r, 4).Value2 = $prods[$i][3]
    }
    $ws1.Cells.Item($r, 4).NumberFormat = "#,##0"
}

# Borders
foreach ($rng in @("A4:C6","A9:B15","A18:D23")) {
    $r = $ws1.Range($rng)
    for ($b = 7; $b -le 10; $b++) { $r.Borders.Item($b).LineStyle = 1; $r.Borders.Item($b).Weight = 2 }
}

# ---- Sheet2: Daily Analysis ----
$ws2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws1)
$ws2.Name = "DailyAnalysis"

$ws2.Columns.Item(1).ColumnWidth = 14
for ($c = 2; $c -le 9; $c++) { $ws2.Columns.Item($c).ColumnWidth = 16 }

$c = $ws2.Range("A1")
$c.Value2 = [char]0xC77C + [char]0xBCC4 + " " + [char]0xC6D0 + [char]0xAC00 + " " + [char]0xBD84 + [char]0xC11D
$ws2.Range("A1:I1").MergeCells = $true
$c.Font.Size = 16; $c.Font.Bold = $true
$c.Interior.Color = 0x783C28; $c.Font.Color = 0xFFFFFF; $c.HorizontalAlignment = -4108

# Guide
$ws2.Range("A2").Value2 = "* A,B " + [char]0xC5F4 + [char]0xC5D0 + " " + [char]0xB0A0 + [char]0xC9DC + [char]0xC640 + " " + [char]0xC0B0 + [char]0xC9C0 + [char]0xAC00 + [char]0xB97C + " " + [char]0xC785 + [char]0xB825 + [char]0xD558 + [char]0xC138 + [char]0xC694
$ws2.Range("A2:I2").MergeCells = $true
$ws2.Range("A2").Font.Color = 0x0000CC

# Headers
$hdr = @(
    [char]0xB0A0 + [char]0xC9DC,
    [char]0xC0B0 + [char]0xC9C0 + [char]0xAC00 + "(won/kg)",
    [char]0xC21C + [char]0xC0B4 + [char]0xD658 + [char]0xC0B0 + [char]0xAC00,
    [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + [char]0xD569 + [char]0xACC4,
    [char]0xC801 + [char]0xC815 + [char]0xC6D0 + [char]0xAC00,
    [char]0xC0C1 + [char]0xD488 + [char]0xBA85,
    [char]0xACE0 + [char]0xC815 + [char]0xB0A9 + [char]0xD488 + [char]0xC6D0 + [char]0xAC00,
    [char]0xAD34 + [char]0xB9AC + [char]0xAE08 + [char]0xC561,
    [char]0xAD34 + [char]0xB9AC + [char]0xC728 + "(%)"
)
for ($i = 0; $i -lt $hdr.Count; $i++) { $ws2.Cells.Item(3, $i+1).Value2 = $hdr[$i] }
$r = $ws2.Range("A3:I3")
$r.Font.Bold = $true; $r.Interior.Color = 0xE8D8C8; $r.HorizontalAlignment = -4108; $r.WrapText = $true; $r.RowHeight = 30
for ($b = 7; $b -le 10; $b++) { $r.Borders.Item($b).LineStyle = 1; $r.Borders.Item($b).Weight = 2 }

# Default product name for first row
$ws2.Cells.Item(4, 6).Value2 = $prods[0][0]

# Formulas for 60 rows
for ($row = 4; $row -le 63; $row++) {
    $ws2.Cells.Item($row, 1).NumberFormat = "yyyy-mm-dd"
    $ws2.Cells.Item($row, 2).Interior.Color = 0xCCFFFF
    $ws2.Cells.Item($row, 2).NumberFormat = "#,##0"

    $ws2.Cells.Item($row, 3).Formula = "=IF(B$row="""","""",B$row/(Settings!B6/100))"
    $ws2.Cells.Item($row, 3).NumberFormat = "#,##0"

    $ws2.Cells.Item($row, 4).Formula = "=IF(B$row="""","""",Settings!B15)"
    $ws2.Cells.Item($row, 4).NumberFormat = "#,##0"

    $ws2.Cells.Item($row, 5).Formula = "=IF(B$row="""","""",C$row+D$row)"
    $ws2.Cells.Item($row, 5).NumberFormat = "#,##0"
    $ws2.Cells.Item($row, 5).Font.Bold = $true

    $ws2.Cells.Item($row, 7).Formula = "=IF(F$row="""","""",IFERROR(VLOOKUP(F$row,Settings!A19:C23,3,FALSE)/VLOOKUP(F$row,Settings!A19:C23,2,FALSE)*1000,""""))"
    $ws2.Cells.Item($row, 7).NumberFormat = "#,##0"

    $ws2.Cells.Item($row, 8).Formula = "=IF(OR(E$row="""",G$row=""""),"""",E$row-G$row)"
    $ws2.Cells.Item($row, 8).NumberFormat = "#,##0"

    $ws2.Cells.Item($row, 9).Formula = "=IF(OR(E$row="""",G$row=""""),"""",H$row/G$row*100)"
    $ws2.Cells.Item($row, 9).NumberFormat = "0.0"
}

# Conditional formatting for gap rate
$rng = $ws2.Range("I4:I63")
$cf = $rng.FormatConditions.Add(1, 5, "=-5", "=5")
$cf.Interior.Color = 0xCCFFCC; $cf.Font.Color = 0x006600
$cf = $rng.FormatConditions.Add(1, 5, "=5", "=10")
$cf.Interior.Color = 0xCCFFFF; $cf.Font.Color = 0x006699
$cf = $rng.FormatConditions.Add(1, 5, "=-10", "=-5")
$cf.Interior.Color = 0xCCFFFF; $cf.Font.Color = 0x006699
$cf = $rng.FormatConditions.Add(1, 5, "=10", "=999")
$cf.Interior.Color = 0xCCCCFF; $cf.Font.Color = 0x0000CC; $cf.Font.Bold = $true
$cf = $rng.FormatConditions.Add(1, 5, "=-999", "=-10")
$cf.Interior.Color = 0xCCCCFF; $cf.Font.Color = 0x0000CC; $cf.Font.Bold = $true

# ---- Sheet3: Product Analysis ----
$ws3 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws2)
$ws3.Name = "ProductAnalysis"

$ws3.Columns.Item(1).ColumnWidth = 28
for ($c = 2; $c -le 8; $c++) { $ws3.Columns.Item($c).ColumnWidth = 16 }

$c = $ws3.Range("A1")
$c.Value2 = [char]0xC0C1 + [char]0xD488 + [char]0xBCC4 + " " + [char]0xC6D0 + [char]0xAC00 + " " + [char]0xC5ED + [char]0xC0B0
$ws3.Range("A1:H1").MergeCells = $true
$c.Font.Size = 16; $c.Font.Bold = $true
$c.Interior.Color = 0x783C28; $c.Font.Color = 0xFFFFFF; $c.HorizontalAlignment = -4108

$ws3.Range("C2").Value2 = [char]0xC0B0 + [char]0xC9C0 + [char]0xAC00 + " " + [char]0xC785 + [char]0xB825 + " ->"
$ws3.Range("C2").Font.Bold = $true
$ws3.Range("D2").Interior.Color = 0xCCFFFF
$ws3.Range("D2").NumberFormat = "#,##0"
$ws3.Range("D2").Font.Size = 14; $ws3.Range("D2").Font.Bold = $true

$phdr = @(
    [char]0xC0C1 + [char]0xD488 + [char]0xBA85,
    [char]0xC911 + [char]0xB7C9 + "(g)",
    [char]0xACE0 + [char]0xC815 + [char]0xC6D0 + [char]0xAC00,
    "KG" + [char]0xB2F9 + " " + [char]0xACE0 + [char]0xC815 + [char]0xC6D0 + [char]0xAC00,
    [char]0xC6D0 + [char]0xC721 + [char]0xBE44 + [char]0xC6A9,
    [char]0xC5ED + [char]0xC0B0 + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44,
    "KG" + [char]0xB2F9 + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44,
    [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + [char]0xC728 + "(%)"
)
for ($i = 0; $i -lt $phdr.Count; $i++) { $ws3.Cells.Item(4, $i+1).Value2 = $phdr[$i] }
$r = $ws3.Range("A4:H4")
$r.Font.Bold = $true; $r.Interior.Color = 0xE8D8C8; $r.HorizontalAlignment = -4108; $r.WrapText = $true

for ($i = 0; $i -lt 5; $i++) {
    $row = 5 + $i; $sRow = 19 + $i
    $ws3.Cells.Item($row, 1).Formula = "=Settings!A$sRow"
    $ws3.Cells.Item($row, 2).Formula = "=Settings!B$sRow"
    $ws3.Cells.Item($row, 2).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 3).Formula = "=Settings!C$sRow"
    $ws3.Cells.Item($row, 3).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 4).Formula = "=IF(C$row=0,"""",C$row/B$row*1000)"
    $ws3.Cells.Item($row, 4).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 5).Formula = '=IF(OR($D$2="",B' + $row + '=0),"",(($D$2/(Settings!B6/100))*(B' + $row + '/1000)))'
    $ws3.Cells.Item($row, 5).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 6).Formula = "=IF(OR(C$row=0,E$row=""""),"""",C$row-E$row)"
    $ws3.Cells.Item($row, 6).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 6).Font.Bold = $true
    $ws3.Cells.Item($row, 7).Formula = "=IF(F$row="""","""",F$row/B$row*1000)"
    $ws3.Cells.Item($row, 7).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 8).Formula = "=IF(OR(F$row="""",C$row=0),"""",F$row/C$row*100)"
    $ws3.Cells.Item($row, 8).NumberFormat = "0.0"
}

# Borders
$r = $ws3.Range("A4:H9")
for ($b = 7; $b -le 10; $b++) { $r.Borders.Item($b).LineStyle = 1; $r.Borders.Item($b).Weight = 2 }

# Guide text
$ws3.Range("A11").Value2 = [char]0x25A0 + " " + [char]0xD574 + [char]0xC11D + " " + [char]0xAC00 + [char]0xC774 + [char]0xB4DC
$ws3.Range("A11").Font.Bold = $true; $ws3.Range("A11").Font.Size = 11
$ws3.Range("A12").Value2 = [char]0x2022 + " " + [char]0xC5ED + [char]0xC0B0 + [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + " = " + [char]0xB0A9 + [char]0xD488 + [char]0xC6D0 + [char]0xAC00 + " - " + [char]0xC6D0 + [char]0xC721 + [char]0xBE44 + [char]0xC6A9
$ws3.Range("A13").Value2 = [char]0x2022 + " " + [char]0xC0B0 + [char]0xC9C0 + [char]0xAC00 + [char]0xD558 + [char]0xB77D + " + " + [char]0xB0A9 + [char]0xD488 + [char]0xAC00 + [char]0xACE0 + [char]0xC815 + " = " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + [char]0xBE44 + [char]0xC728 + [char]0xC99D + [char]0xAC00 + " = " + [char]0xD611 + [char]0xC0C1 + [char]0xD3EC + [char]0xC778 + [char]0xD2B8
$ws3.Range("A14").Value2 = [char]0x2022 + " " + [char]0xAC00 + [char]0xACF5 + [char]0xBE44 + [char]0xBE44 + [char]0xC728 + " 60%" + [char]0xC774 + [char]0xC0C1 + " = " + [char]0xACFC + [char]0xB3C4 + [char]0xD55C + " " + [char]0xB9C8 + [char]0xC9C4 + " " + [char]0xC758 + [char]0xC2EC

# Print setup
foreach ($ws in @($ws1, $ws2, $ws3)) { $ws.PageSetup.Orientation = 2; $ws.PageSetup.Zoom = 80 }

# Save
$wb.SaveAs($savePath, 51)
$wb.Close()
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws3) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws2) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws1) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
[GC]::Collect()
Write-Host "DONE: $savePath"
