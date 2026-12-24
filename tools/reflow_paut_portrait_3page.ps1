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
  foreach($r in 4..10){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','34');$row.SetAttribute('customHeight','1')}
  foreach($r in 13,14){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','42');$row.SetAttribute('customHeight','1')}
  $doc.SelectSingleNode('//x:row[@r="15"]',$ns).SetAttribute('ht','38')
  $doc.SelectSingleNode('//x:row[@r="18"]',$ns).SetAttribute('ht','44')
  $setup=$doc.SelectSingleNode('//x:pageSetup',$ns);$setup.SetAttribute('orientation','portrait');$setup.SetAttribute('paperSize','9');$setup.SetAttribute('fitToWidth','1');$setup.SetAttribute('fitToHeight','0')
  $breaks=$doc.SelectSingleNode('//x:rowBreaks',$ns)
  if(-not $breaks){$breaks=$doc.CreateElement('rowBreaks',$uri);$headerFooter=$doc.SelectSingleNode('//x:headerFooter',$ns);[void]$headerFooter.ParentNode.InsertAfter($breaks,$headerFooter)}
  while($breaks.HasChildNodes){[void]$breaks.RemoveChild($breaks.FirstChild)}
  $breaks.SetAttribute('count','2');$breaks.SetAttribute('manualBreakCount','2')
  foreach($id in '17','50'){$b=$doc.CreateElement('brk',$uri);$b.SetAttribute('id',$id);$b.SetAttribute('min','0');$b.SetAttribute('max','16383');$b.SetAttribute('man','1');[void]$breaks.AppendChild($b)}
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()

  $wbEntry=$zip.GetEntry('xl/workbook.xml');$reader=[IO.StreamReader]::new($wbEntry.Open(),[Text.Encoding]::UTF8);[xml]$wb=$reader.ReadToEnd();$reader.Dispose();$wbn=[Xml.XmlNamespaceManager]::new($wb.NameTable);$wbn.AddNamespace('x',$uri)
  $defined=$wb.SelectSingleNode('//x:definedNames',$wbn);$existing=$wb.SelectSingleNode('//x:definedName[@name="_xlnm.Print_Titles"]',$wbn)
  if(-not $existing){$existing=$wb.CreateElement('definedName',$uri);$existing.SetAttribute('name','_xlnm.Print_Titles');$existing.SetAttribute('localSheetId','0');[void]$defined.AppendChild($existing)}
  $existing.InnerText="'소자 활성도 점검'!`$18:`$18"
  $wbEntry.Delete();$newWb=$zip.CreateEntry('xl/workbook.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($newWb.Open(),[Text.UTF8Encoding]::new($false));$wb.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
