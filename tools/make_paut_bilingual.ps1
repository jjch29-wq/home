param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Destination
)

$ErrorActionPreference = 'Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$labels = [ordered]@{
    'A2'  = "PAUT 소자 활성도 점검 기록 / PAUT Element Activity Check Record"
    'A4'  = "프로젝트명 / Project"
    'J4'  = "절차서 번호 / Procedure No."
    'A5'  = "검사 위치 / Joint No."
    'J5'  = "점검일 / Check Date"
    'A6'  = "장비 모델 / Unit Model"
    'J6'  = "장비 S/N / Unit S/N"
    'A7'  = "탐촉자 모델 / Probe Model"
    'E7'  = "탐촉자 S/N / Probe S/N"
    'J7'  = "주파수 / Frequency (MHz)"
    'N7'  = "총 소자 수 / Total Elements"
    'A8'  = "웨지 모델 / Wedge Model"
    'E8'  = "웨지 S/N / Wedge S/N"
    'J8'  = "케이블 종류/길이 / Cable Type/Length"
    'N8'  = "검사원 / Examiner"
    'A9'  = "시험편 / Reference Block"
    'J9'  = "시험편 ID / Block ID"
    'N9'  = "접촉매질 / Couplant"
    'A10' = "기준/이전 점검일 / Baseline/Previous Date"
    'J10' = "소프트웨어/버전 / Software/Version"
    'A12' = "판정 기준 및 요약 / Acceptance Criteria and Summary"
    'A13' = "허용 개인 편차 / Allowable Individual Deviation (±dB)"
    'E13' = "허용 총 비활성 소자 수 / Allowed Total Inactive Elements"
    'J13' = "실제 비활성 소자 수 / Actual Inactive Elements"
    'N13' = "측정 소자 수 / Elements Measured"
    'A14' = "허용 연속 비활성 소자 수 / Allowed Consecutive Inactive Elements"
    'E14' = "실제 최대 연속 비활성 소자 수 / Max. Consecutive Inactive Elements"
    'J14' = "최대 절대편차 / Max. Absolute Deviation (dB)"
    'N14' = "종합 판정 / Overall Result"
    'A15' = "노란색 셀은 현장 입력란입니다. 총/연속 비활성 소자 허용기준은 담당 Level III가 승인한 값을 입력하십시오. / Yellow cells require field input. Enter total and consecutive inactive-element limits approved by the responsible Level III."
    'B18' = "기준/이전 게인 / Baseline/Previous Gain (dB)"
    'C18' = "현재 게인 / Current Gain (dB)"
    'D18' = "편차 / Deviation (dB)"
    'E18' = "절대편차 / Absolute Deviation (dB)"
    'F18' = "응답 상태 / Response"
    'G18' = "자동 판정 / Auto Result"
    'H18' = "비고 / Remarks"
    'K18' = "기준/이전 게인 / Baseline/Previous Gain (dB)"
    'L18' = "현재 게인 / Current Gain (dB)"
    'M18' = "편차 / Deviation (dB)"
    'N18' = "절대편차 / Absolute Deviation (dB)"
    'O18' = "응답 상태 / Response"
    'P18' = "자동 판정 / Auto Result"
    'Q18' = "비고 / Remarks"
    'A52' = "근거 / Reference: SIS H 264 KI Rev.0, 5.1.4 Determination of Phased Array Element Activity (pp. 24–25). 개별 소자 응답은 이전 평가 및 소자 상호 간 ±2 dB 기준을 확인한다. / Verify each element response against the previous assessment and the ±2 dB inter-element criterion."
    'A54' = "점검 결과 / 조치사항`nInspection Results / Corrective Actions"
    'A58' = "점검자 / Examiner"
    'E58' = "서명 / Signature"
    'J58' = "검토자 / Reviewer (Level II/III)"
    'N58' = "서명 / Signature"
    'A59' = "승인자 / Approver (Level III)"
    'E59' = "서명 / Signature"
    'J59' = "승인일 / Approval Date"
}

$rowHeights = @{'2'='32';'4'='34';'5'='34';'6'='34';'7'='34';'8'='34';'9'='34';'10'='34';'12'='24';'13'='48';'14'='48';'15'='34';'18'='42';'52'='30';'54'='32';'58'='34';'59'='34'}

$zip = [IO.Compression.ZipFile]::Open($Destination, [IO.Compression.ZipArchiveMode]::Update)
try {
    $entry = $zip.GetEntry('xl/worksheets/sheet1.xml')
    $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
    $xmlText = $reader.ReadToEnd()
    $reader.Dispose()

    $doc = [xml]$xmlText
    $ns = [Xml.XmlNamespaceManager]::new($doc.NameTable)
    $ns.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')

    foreach ($address in $labels.Keys) {
        $cell = $doc.SelectSingleNode("//x:c[@r='$address']", $ns)
        if (-not $cell) { throw "Cell $address was not found." }
        $cell.SetAttribute('t', 'inlineStr')
        $is = $cell.SelectSingleNode('x:is', $ns)
        if (-not $is) {
            $is = $doc.CreateElement('is', $ns.LookupNamespace('x'))
            [void]$cell.AppendChild($is)
        }
        while ($is.HasChildNodes) { [void]$is.RemoveChild($is.FirstChild) }
        $t = $doc.CreateElement('t', $ns.LookupNamespace('x'))
        $t.InnerText = $labels[$address]
        [void]$is.AppendChild($t)
    }

    foreach ($rowNumber in $rowHeights.Keys) {
        $row = $doc.SelectSingleNode("//x:row[@r='$rowNumber']", $ns)
        if ($row) {
            $row.SetAttribute('ht', $rowHeights[$rowNumber])
            $row.SetAttribute('customHeight', '1')
        }
    }

    $entry.Delete()
    $newEntry = $zip.CreateEntry('xl/worksheets/sheet1.xml', [IO.Compression.CompressionLevel]::Optimal)
    $utf8NoBom = [Text.UTF8Encoding]::new($false)
    $writer = [IO.StreamWriter]::new($newEntry.Open(), $utf8NoBom)
    $doc.Save($writer)
    $writer.Dispose()
}
finally {
    $zip.Dispose()
}

Write-Output $Destination
