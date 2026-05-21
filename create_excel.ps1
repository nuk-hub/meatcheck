# -*- coding: utf-8 -*-
# 오리 산지 원가 연동 엑셀 생성 스크립트

$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$wb = $excel.Workbooks.Add()

# ============================================================
# Sheet 1: 설정 (Settings)
# ============================================================
$ws1 = $wb.Worksheets.Item(1)
$ws1.Name = "설정"

# 컬럼 너비
$ws1.Columns.Item(1).ColumnWidth = 25
$ws1.Columns.Item(2).ColumnWidth = 18
$ws1.Columns.Item(3).ColumnWidth = 15
$ws1.Columns.Item(4).ColumnWidth = 30

# 타이틀
$ws1.Range("A1").Value2 = "오리 산지 원가 연동 시스템 - 설정"
$ws1.Range("A1:D1").MergeCells = $true
$ws1.Range("A1").Font.Size = 16
$ws1.Range("A1").Font.Bold = $true
$ws1.Range("A1").Interior.Color = 0x783C28  # 짙은 파란색 (BGR)
$ws1.Range("A1").Font.Color = 0xFFFFFF
$ws1.Range("A1").HorizontalAlignment = -4108  # center

# --- 실수율 설정 ---
$ws1.Range("A3").Value2 = "■ 실수율 설정 (뼈 제거)"
$ws1.Range("A3").Font.Bold = $true
$ws1.Range("A3").Font.Size = 12
$ws1.Range("A3").Interior.Color = 0xF0E0D0

$ws1.Range("A4").Value2 = "항목"
$ws1.Range("B4").Value2 = "비율 (%)"
$ws1.Range("C4").Value2 = "참고"
$r = $ws1.Range("A4:C4")
$r.Font.Bold = $true
$r.Interior.Color = 0xE8D8C8

$ws1.Range("A5").Value2 = "뼈 비율 (도체 대비)"
$ws1.Range("B5").Value2 = 17.5
$ws1.Range("B5").NumberFormat = "0.0"
$ws1.Range("C5").Value2 = "학술자료: 15~20%"

$ws1.Range("A6").Value2 = "순살 실수율"
$ws1.Range("B6").Formula = "=100-B5"
$ws1.Range("B6").NumberFormat = "0.0"
$ws1.Range("C6").Value2 = "=100%-뼈비율"
$ws1.Range("B6").Interior.Color = 0xCCFFCC

# --- 가공비 설정 ---
$ws1.Range("A8").Value2 = "■ 가공비 설정 (KG당)"
$ws1.Range("A8").Font.Bold = $true
$ws1.Range("A8").Font.Size = 12
$ws1.Range("A8").Interior.Color = 0xF0E0D0

$ws1.Range("A9").Value2 = "항목"
$ws1.Range("B9").Value2 = "단가 (원/kg)"
$ws1.Range("C9").Value2 = "비고"
$r = $ws1.Range("A9:C9")
$r.Font.Bold = $true
$r.Interior.Color = 0xE8D8C8

$ws1.Range("A10").Value2 = "훈제 가공비"
$ws1.Range("B10").Value2 = 1500
$ws1.Range("B10").NumberFormat = "#,##0"

$ws1.Range("A11").Value2 = "슬라이스 가공비"
$ws1.Range("B11").Value2 = 500
$ws1.Range("B11").NumberFormat = "#,##0"

$ws1.Range("A12").Value2 = "포장비"
$ws1.Range("B12").Value2 = 300
$ws1.Range("B12").NumberFormat = "#,##0"

$ws1.Range("A13").Value2 = "유통비"
$ws1.Range("B13").Value2 = 800
$ws1.Range("B13").NumberFormat = "#,##0"

$ws1.Range("A14").Value2 = "기타 경비"
$ws1.Range("B14").Value2 = 200
$ws1.Range("B14").NumberFormat = "#,##0"

$ws1.Range("A15").Value2 = "가공비 합계"
$ws1.Range("B15").Formula = "=SUM(B10:B14)"
$ws1.Range("B15").NumberFormat = "#,##0"
$ws1.Range("A15").Font.Bold = $true
$ws1.Range("B15").Font.Bold = $true
$ws1.Range("B15").Interior.Color = 0xCCFFCC

# --- 내 상품 설정 ---
$ws1.Range("A17").Value2 = "■ 내 상품 고정 원가 (납품받는 가격)"
$ws1.Range("A17").Font.Bold = $true
$ws1.Range("A17").Font.Size = 12
$ws1.Range("A17").Interior.Color = 0xF0E0D0

$ws1.Range("A18").Value2 = "상품명"
$ws1.Range("B18").Value2 = "중량(g)"
$ws1.Range("C18").Value2 = "원가(현재)"
$ws1.Range("D18").Value2 = "원가(행사)"
$r = $ws1.Range("A18:D18")
$r.Font.Bold = $true
$r.Interior.Color = 0xE8D8C8

# 상품 데이터
$products = @(
    @("(팜덕)스모크훈제오리", 500, 7650, 6500),
    @("(팜덕)다향훈제오리슬라이스", 600, 9700, 7800),
    @("다향훈제슬라이스", 540, 8850, 0),
    @("다향훈제오리", 400, 6000, 0),
    @("광동식 훈제오리", 600, 10900, 0)
)

for ($i = 0; $i -lt $products.Count; $i++) {
    $row = 19 + $i
    $ws1.Cells.Item($row, 1).Value2 = $products[$i][0]
    $ws1.Cells.Item($row, 2).Value2 = $products[$i][1]
    $ws1.Cells.Item($row, 2).NumberFormat = "#,##0"
    $ws1.Cells.Item($row, 3).Value2 = $products[$i][2]
    $ws1.Cells.Item($row, 3).NumberFormat = "#,##0"
    if ($products[$i][3] -gt 0) {
        $ws1.Cells.Item($row, 4).Value2 = $products[$i][3]
    }
    $ws1.Cells.Item($row, 4).NumberFormat = "#,##0"
}

# 테두리 적용
foreach ($rng in @("A4:C6", "A9:C15", "A18:D23")) {
    $r = $ws1.Range($rng)
    for ($b = 7; $b -le 10; $b++) {
        $r.Borders.Item($b).LineStyle = 1
        $r.Borders.Item($b).Weight = 2
    }
}

# ============================================================
# Sheet 2: 원가분석 (Cost Analysis)
# ============================================================
$ws2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws1)
$ws2.Name = "원가분석"

$ws2.Columns.Item(1).ColumnWidth = 14
$ws2.Columns.Item(2).ColumnWidth = 16
$ws2.Columns.Item(3).ColumnWidth = 16
$ws2.Columns.Item(4).ColumnWidth = 16
$ws2.Columns.Item(5).ColumnWidth = 16
$ws2.Columns.Item(6).ColumnWidth = 16
$ws2.Columns.Item(7).ColumnWidth = 18
$ws2.Columns.Item(8).ColumnWidth = 16
$ws2.Columns.Item(9).ColumnWidth = 14

# 타이틀
$ws2.Range("A1").Value2 = "오리 산지 원가 분석 대시보드"
$ws2.Range("A1:I1").MergeCells = $true
$ws2.Range("A1").Font.Size = 16
$ws2.Range("A1").Font.Bold = $true
$ws2.Range("A1").Interior.Color = 0x783C28
$ws2.Range("A1").Font.Color = 0xFFFFFF
$ws2.Range("A1").HorizontalAlignment = -4108

# 안내문
$ws2.Range("A2").Value2 = "※ B열에 다봄 산지 도매가(20~26호 평균 KG당)를 입력하세요. 나머지는 자동 계산됩니다."
$ws2.Range("A2:I2").MergeCells = $true
$ws2.Range("A2").Font.Color = 0x0000CC
$ws2.Range("A2").Font.Size = 10

# 헤더
$headers = @("날짜", "산지가(원/kg)`n(뼈포함)", "순살환산가`n(원/kg)", "가공비합계`n(원/kg)", "적정원가`n(원/kg)", "상품명", "고정납품원가`n(원/kg)", "괴리금액`n(원/kg)", "괴리율(%)")
for ($c = 0; $c -lt $headers.Count; $c++) {
    $ws2.Cells.Item(3, $c+1).Value2 = $headers[$c]
}
$r = $ws2.Range("A3:I3")
$r.Font.Bold = $true
$r.Interior.Color = 0xE8D8C8
$r.HorizontalAlignment = -4108
$r.WrapText = $true
$r.RowHeight = 40
for ($b = 7; $b -le 10; $b++) {
    $r.Borders.Item($b).LineStyle = 1
    $r.Borders.Item($b).Weight = 2
}

# 데이터 행 (60일분 - 넉넉하게)
for ($row = 4; $row -le 63; $row++) {
    # A: 날짜 (수동입력)
    $ws2.Cells.Item($row, 1).NumberFormat = "yyyy-mm-dd"

    # B: 산지가 (수동입력) - 노란색 배경
    $ws2.Cells.Item($row, 2).Interior.Color = 0xCCFFFF
    $ws2.Cells.Item($row, 2).NumberFormat = "#,##0"

    # C: 순살환산가 = 산지가 / (실수율/100)
    $ws2.Cells.Item($row, 3).Formula = "=IF(B$row="""","""",B$row/(" + "'" + "설정" + "'" + "!B6/100))"
    $ws2.Cells.Item($row, 3).NumberFormat = "#,##0"

    # D: 가공비합계
    $ws2.Cells.Item($row, 4).Formula = "=IF(B$row="""",""""," + "'" + "설정" + "'" + "!B15)"
    $ws2.Cells.Item($row, 4).NumberFormat = "#,##0"

    # E: 적정원가 = 순살환산가 + 가공비
    $ws2.Cells.Item($row, 5).Formula = "=IF(B$row="""","""",C$row+D$row)"
    $ws2.Cells.Item($row, 5).NumberFormat = "#,##0"
    $ws2.Cells.Item($row, 5).Font.Bold = $true

    # F: 상품명 (첫 행에 기본값)
    if ($row -eq 4) {
        $ws2.Cells.Item($row, 6).Value2 = "(팜덕)스모크훈제오리"
    }

    # G: 고정납품원가(KG당) - 상품의 원가를 중량으로 나눈 KG단가
    # VLOOKUP으로 설정 시트에서 가져오기
    $ws2.Cells.Item($row, 7).Formula = "=IF(F$row="""","""",IFERROR(VLOOKUP(F$row," + "'" + "설정" + "'" + "!A19:C23,3,FALSE)/VLOOKUP(F$row," + "'" + "설정" + "'" + "!A19:C23,2,FALSE)*1000,""""))"
    $ws2.Cells.Item($row, 7).NumberFormat = "#,##0"

    # H: 괴리금액 = 적정원가 - 고정납품원가
    $ws2.Cells.Item($row, 8).Formula = "=IF(OR(E$row="""",G$row=""""),"""",E$row-G$row)"
    $ws2.Cells.Item($row, 8).NumberFormat = "#,##0"

    # I: 괴리율 = 괴리금액 / 고정납품원가 × 100
    $ws2.Cells.Item($row, 9).Formula = "=IF(OR(E$row="""",G$row=""""),"""",H$row/G$row*100)"
    $ws2.Cells.Item($row, 9).NumberFormat = "0.0"
}

# 괴리율 조건부 서식
$rng = $ws2.Range("I4:I63")
# 녹색: -5 ~ +5
$cf1 = $rng.FormatConditions.Add(1, 5, "=-5", "=5")  # Between
$cf1.Interior.Color = 0xCCFFCC
$cf1.Font.Color = 0x006600

# 노란색: |5~10|
$cf2 = $rng.FormatConditions.Add(1, 5, "=5", "=10")
$cf2.Interior.Color = 0xCCFFFF
$cf2.Font.Color = 0x006699

$cf3 = $rng.FormatConditions.Add(1, 5, "=-10", "=-5")
$cf3.Interior.Color = 0xCCFFFF
$cf3.Font.Color = 0x006699

# 빨간색: >10 또는 <-10
$cf4 = $rng.FormatConditions.Add(1, 5, "=10", "=999")
$cf4.Interior.Color = 0xCCCCFF
$cf4.Font.Color = 0x0000CC
$cf4.Font.Bold = $true

$cf5 = $rng.FormatConditions.Add(1, 5, "=-999", "=-10")
$cf5.Interior.Color = 0xCCCCFF
$cf5.Font.Color = 0x0000CC
$cf5.Font.Bold = $true

# 괴리금액 조건부 서식
$rngH = $ws2.Range("H4:H63")
$cfH1 = $rngH.FormatConditions.Add(1, 6, "=0") # > 0 (원가가 납품가보다 높음 = 유리)
$cfH1.Font.Color = 0x0000CC

$cfH2 = $rngH.FormatConditions.Add(1, 4, "=0") # < 0 (원가가 납품가보다 낮음 = 불리)
$cfH2.Font.Color = 0x006600

# 테두리
$dataRange = $ws2.Range("A3:I63")
for ($b = 7; $b -le 10; $b++) {
    $dataRange.Borders.Item($b).LineStyle = 1
    $dataRange.Borders.Item($b).Weight = 2
    $dataRange.Borders.Item($b).Color = 0xCCCCCC
}

# ============================================================
# Sheet 3: 상품별분석 (Product Analysis)
# ============================================================
$ws3 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws2)
$ws3.Name = "상품별분석"

$ws3.Columns.Item(1).ColumnWidth = 25
$ws3.Columns.Item(2).ColumnWidth = 12
$ws3.Columns.Item(3).ColumnWidth = 15
$ws3.Columns.Item(4).ColumnWidth = 15
$ws3.Columns.Item(5).ColumnWidth = 15
$ws3.Columns.Item(6).ColumnWidth = 15
$ws3.Columns.Item(7).ColumnWidth = 15
$ws3.Columns.Item(8).ColumnWidth = 15

$ws3.Range("A1").Value2 = "상품별 원가 역산 분석"
$ws3.Range("A1:H1").MergeCells = $true
$ws3.Range("A1").Font.Size = 16
$ws3.Range("A1").Font.Bold = $true
$ws3.Range("A1").Interior.Color = 0x783C28
$ws3.Range("A1").Font.Color = 0xFFFFFF
$ws3.Range("A1").HorizontalAlignment = -4108

$ws3.Range("A2").Value2 = "※ B2에 오늘의 산지 도매가(원/kg)를 입력하세요"
$ws3.Range("A2").Font.Color = 0x0000CC
$ws3.Range("C2").Value2 = "산지가 입력 →"
$ws3.Range("C2").Font.Bold = $true
$ws3.Range("D2").Interior.Color = 0xCCFFFF
$ws3.Range("D2").NumberFormat = "#,##0"
$ws3.Range("D2").Font.Size = 14
$ws3.Range("D2").Font.Bold = $true

# 헤더
$pHeaders = @("상품명", "중량(g)", "고정원가(원)", "KG당 고정원가", "원육비용(원)", "역산 가공비(원)", "KG당 가공비", "가공비 비율(%)")
for ($c = 0; $c -lt $pHeaders.Count; $c++) {
    $ws3.Cells.Item(4, $c+1).Value2 = $pHeaders[$c]
}
$r = $ws3.Range("A4:H4")
$r.Font.Bold = $true
$r.Interior.Color = 0xE8D8C8
$r.HorizontalAlignment = -4108
$r.WrapText = $true

# 상품별 수식
for ($i = 0; $i -lt 5; $i++) {
    $row = 5 + $i
    $sRow = 19 + $i  # 설정 시트의 상품 행

    # A: 상품명
    $ws3.Cells.Item($row, 1).Formula = "=" + "'" + "설정" + "'" + "!A$sRow"

    # B: 중량
    $ws3.Cells.Item($row, 2).Formula = "=" + "'" + "설정" + "'" + "!B$sRow"
    $ws3.Cells.Item($row, 2).NumberFormat = "#,##0"

    # C: 고정원가
    $ws3.Cells.Item($row, 3).Formula = "=" + "'" + "설정" + "'" + "!C$sRow"
    $ws3.Cells.Item($row, 3).NumberFormat = "#,##0"

    # D: KG당 고정원가
    $ws3.Cells.Item($row, 4).Formula = "=IF(C$row=0,"""",C$row/B$row*1000)"
    $ws3.Cells.Item($row, 4).NumberFormat = "#,##0"

    # E: 원육비용 = (산지가/실수율) × (중량/1000)
    $ws3.Cells.Item($row, 5).Formula = "=IF(OR(`$D`$2="""",B$row=0),"""",((`$D`$2/(" + "'" + "설정" + "'" + "!B6/100))*(B$row/1000)))"
    $ws3.Cells.Item($row, 5).NumberFormat = "#,##0"

    # F: 역산 가공비 = 고정원가 - 원육비용
    $ws3.Cells.Item($row, 6).Formula = "=IF(OR(C$row=0,E$row=""""),"""",C$row-E$row)"
    $ws3.Cells.Item($row, 6).NumberFormat = "#,##0"
    $ws3.Cells.Item($row, 6).Font.Bold = $true

    # G: KG당 가공비
    $ws3.Cells.Item($row, 7).Formula = "=IF(F$row="""","""",F$row/B$row*1000)"
    $ws3.Cells.Item($row, 7).NumberFormat = "#,##0"

    # H: 가공비 비율 = 가공비 / 고정원가
    $ws3.Cells.Item($row, 8).Formula = "=IF(OR(F$row="""",C$row=0),"""",F$row/C$row*100)"
    $ws3.Cells.Item($row, 8).NumberFormat = "0.0"
}

# 테두리
$r = $ws3.Range("A4:H9")
for ($b = 7; $b -le 10; $b++) {
    $r.Borders.Item($b).LineStyle = 1
    $r.Borders.Item($b).Weight = 2
}

# 설명 추가
$ws3.Range("A11").Value2 = "■ 해석 가이드"
$ws3.Range("A11").Font.Bold = $true
$ws3.Range("A11").Font.Size = 11

$ws3.Range("A12").Value2 = "• 역산 가공비 = 내 납품원가 - 원육비용 (산지가 기반)"
$ws3.Range("A13").Value2 = "• 산지가가 떨어지는데 납품원가 그대로 → 가공비 비율 증가 → 협상 포인트"
$ws3.Range("A14").Value2 = "• 산지가가 올라가면 → 가공비 비율 감소 → 납품가 인상 근거"
$ws3.Range("A15").Value2 = "• 가공비 비율이 60% 이상이면 과도한 마진이 의심됨"
$ws3.Range("A12:A15").Font.Size = 10

# ============================================================
# 인쇄 설정
# ============================================================
foreach ($ws in @($ws1, $ws2, $ws3)) {
    $ws.PageSetup.Orientation = 2  # Landscape
    $ws.PageSetup.Zoom = 80
}

# ============================================================
# 저장
# ============================================================
$savePath = "c:\Users\Administrator\Downloads\오리산지원가연동프로그램\오리_산지원가_분석.xlsx"
$wb.SaveAs($savePath, 51)  # xlOpenXMLWorkbook

$wb.Close()
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws3) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws2) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws1) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
[GC]::Collect()

Write-Host "엑셀 파일 생성 완료: $savePath"
