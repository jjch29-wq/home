param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$labels=[ordered]@{
'A2'='PAUT 소자 활성도 점검 기록 / PAUT Element Activity Check Record'
'A4'='프로젝트명 / Project'; 'E4'='절차서 번호 / Procedure No.'
'A5'='검사 위치 / Joint No.'; 'E5'='점검일 / Check Date'
'A6'='장비 모델 / Unit Model'; 'E6'='장비 S/N / Unit S/N'
'A7'='탐촉자 모델 / Probe Model'; 'C7'='탐촉자 S/N / Probe S/N'
'E7'='주파수 / Frequency (MHz)'; 'G7'='총 소자 수 / Total Elements'
'A8'='웨지 모델 / Wedge Model'; 'C8'='웨지 S/N / Wedge S/N'
'E8'='케이블 종류/길이 / Cable Type/Length'; 'G8'='검사원 / Examiner'
'A9'='시험편 / Reference Block'; 'E9'='시험편 ID / Block ID'; 'G9'='접촉매질 / Couplant'
'A10'='기준/이전 점검일 / Baseline/Previous Date'; 'E10'='소프트웨어/버전 / Software/Version'
'A12'='판정 기준 및 요약 / Acceptance Criteria and Summary'
'A13'='허용 게인 편차 / Allowable Gain Deviation (±dB)'
'C13'='허용 총 비활성 소자 수 / Allowed Total Inactive Elements'
'E13'='실제 비활성 소자 수 / Actual Inactive Elements'; 'G13'='측정 소자 수 / Elements Measured'
'A14'='허용 연속 비활성 소자 수 / Allowed Consecutive Inactive Elements'
'C14'='실제 최대 연속 비활성 소자 수 / Max. Consecutive Inactive Elements'
'E14'='최대 절대편차 / Max. Absolute Deviation (dB)'; 'G14'='종합 판정 / Overall Result'
'A15'='노란색 셀은 현장 입력란입니다. 총/연속 비활성 소자 허용기준은 담당 Level III가 승인한 값을 입력하십시오. / Yellow cells require field input. Enter total and consecutive inactive-element limits approved by the responsible Level III.'
'B18'='기준/이전 게인 / Baseline/Previous Gain (dB)'; 'C18'='현재 게인 / Current Gain (dB)'
'D18'='편차 / Deviation (dB)'; 'E18'='절대편차 / Absolute Deviation (dB)'
'F18'='응답 상태 / Response'; 'G18'='자동 판정 / Auto Result'; 'H18'='비고 / Remarks'
'A84'='근거 / Reference: SIS H 264 KI Rev.0, 5.1.4 Determination of Phased Array Element Activity (pp. 24–25). 개별 소자 응답은 이전 평가 및 소자 상호 간 ±2 dB 기준을 확인한다. / Verify each element response against the previous assessment and the ±2 dB inter-element criterion.'
'A86'="점검 결과 / 조치사항`nInspection Results / Corrective Actions"
'A90'='점검자 / Examiner'; 'D90'='서명 / Signature'; 'E90'='검토자 / Reviewer (Level II/III)'
'A91'='승인자 / Approver (Level III)'; 'D91'='서명 / Signature'; 'E91'='승인일 / Approval Date'
}
$heights=@{'2'='34';'4'='36';'5'='36';'6'='36';'7'='36';'8'='36';'9'='36';'10'='36';'12'='26';'13'='54';'14'='54';'15'='38';'18'='46';'84'='34';'86'='34';'90'='38';'91'='38'}
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
 $entry=$zip.GetEntry('xl/worksheets/sheet1.xml'); $reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
 [xml]$doc=$reader.ReadToEnd(); $reader.Dispose(); $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable); $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
 foreach($address in $labels.Keys){$cell=$doc.SelectSingleNode("//x:c[@r='$address']",$ns); if(-not $cell){throw "Cell $address not found"}; $cell.SetAttribute('t','inlineStr'); $is=$cell.SelectSingleNode('x:is',$ns); if(-not $is){$is=$doc.CreateElement('is',$ns.LookupNamespace('x'));[void]$cell.AppendChild($is)}; while($is.HasChildNodes){[void]$is.RemoveChild($is.FirstChild)}; $t=$doc.CreateElement('t',$ns.LookupNamespace('x'));$t.InnerText=$labels[$address];[void]$is.AppendChild($t)}
 foreach($r in $heights.Keys){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);if($row){$row.SetAttribute('ht',$heights[$r]);$row.SetAttribute('customHeight','1')}}
 $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
