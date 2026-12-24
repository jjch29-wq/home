param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
  $uri='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml');$reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd();$reader.Dispose();$ns=[Xml.XmlNamespaceManager]::new($doc.NameTable);$ns.AddNamespace('x',$uri)
  $labels=@{
    'A4'='프로젝트 / Project';'E4'='절차서 / Procedure No.';'A5'='검사 위치 / Joint No.';'E5'='점검일 / Check Date'
    'A6'='장비 모델 / Unit Model';'E6'='장비 번호 / Unit S/N';'A7'='탐촉자 / Probe Model';'C7'='탐촉자 번호 / Probe S/N'
    'E7'='주파수 / Frequency';'G7'='소자 수 / Elements';'A8'='웨지 / Wedge Model';'C8'='웨지 번호 / Wedge S/N'
    'E8'='케이블 / Cable';'G8'='검사원 / Examiner';'A9'='시험편 / Ref. Block';'E9'='시험편 ID / Block ID';'G9'='접촉매질 / Couplant'
    'A10'='기준일 / Baseline Date';'E10'='SW / Version';'A13'='허용편차 / Tolerance (±dB)';'C13'='허용 비활성 / Allowed Inactive'
    'E13'='실제 비활성 / Actual Inactive';'G13'='측정 소자 / Measured';'A14'='허용 연속 / Allowed Consecutive'
    'C14'='최대 연속 / Max. Consecutive';'E14'='최대 편차 / Max. Deviation (dB)';'G14'='종합 판정 / Overall Result'
    'A16'='제조사 / Manufacturer';'E16'='형식 / Probe Type';'A17'='소자 W×L/면적 / Element W×L/Area';'E17'='검사자 자격 / Qualification'
    'B18'="기준/이전 게인`nBaseline/Prev. Gain";'C18'="현재 게인`nCurrent Gain";'D18'="편차`nDelta";'E18'="절대편차`nAbs. Delta"
    'F18'="응답`nResponse";'G18'="자동판정`nAuto Result";'H18'="비고`nRemarks"
  }
  foreach($address in $labels.Keys){$t=$doc.SelectSingleNode("//x:c[@r='$address']/x:is/x:t",$ns);if($t){$t.InnerText=$labels[$address]}}
  $widths=@('18','22','22','15','20','15','22','25');$cols=$doc.SelectNodes('//x:cols/x:col',$ns)
  for($i=0;$i-lt[Math]::Min($cols.Count,$widths.Count);$i++){$cols[$i].SetAttribute('width',$widths[$i])}
  foreach($r in 4..10){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','30');$row.SetAttribute('customHeight','1')}
  foreach($r in 13,14){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','40');$row.SetAttribute('customHeight','1')}
  foreach($pair in @(@('15','28'),@('16','30'),@('17','32'),@('18','42'))){$row=$doc.SelectSingleNode("//x:row[@r='$($pair[0])']",$ns);$row.SetAttribute('ht',$pair[1]);$row.SetAttribute('customHeight','1')}
  $setup=$doc.SelectSingleNode('//x:pageSetup',$ns);$setup.SetAttribute('orientation','landscape');$setup.SetAttribute('paperSize','9');$setup.SetAttribute('fitToWidth','1');$setup.SetAttribute('fitToHeight','2')
  $breaks=$doc.SelectSingleNode('//x:rowBreaks',$ns);while($breaks.HasChildNodes){[void]$breaks.RemoveChild($breaks.FirstChild)};$breaks.SetAttribute('count','1');$breaks.SetAttribute('manualBreakCount','1')
  $b=$doc.CreateElement('brk',$uri);$b.SetAttribute('id','50');$b.SetAttribute('min','0');$b.SetAttribute('max','16383');$b.SetAttribute('man','1');[void]$breaks.AppendChild($b)
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
