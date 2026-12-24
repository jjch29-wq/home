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
  function Set-Text([string]$address,[string]$value){$t=$doc.SelectSingleNode("//x:c[@r='$address']/x:is/x:t",$ns);if(-not$t){throw "Text cell $address not found"};$t.InnerText=$value}
  function Set-Number([string]$address,[string]$value){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);$c.SetAttribute('t','n');$f=$c.SelectSingleNode('x:f',$ns);if($f){[void]$c.RemoveChild($f)};$v=$c.SelectSingleNode('x:v',$ns);if(-not$v){$v=$doc.CreateElement('v',$uri);[void]$c.AppendChild($v)};$v.InnerText=$value}
  function Set-Formula([string]$address,[string]$formula,[string]$style){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);if(-not$c){throw "Formula cell $address not found"};$c.RemoveAttribute('t');$c.SetAttribute('s',$style);$f=$c.SelectSingleNode('x:f',$ns);if(-not$f){$f=$doc.CreateElement('f',$uri);[void]$c.PrependChild($f)};$f.InnerText=$formula;$v=$c.SelectSingleNode('x:v',$ns);if(-not$v){$v=$doc.CreateElement('v',$uri);[void]$c.AppendChild($v)};$v.InnerText=''}
  Set-Text 'A13' '허용 게인편차 / Allowed Gain Variation (±dB)';Set-Number 'B13' '2'
  Set-Text 'C13' '현재 평균 게인 / Current Average Gain (dB)';Set-Formula 'D13' 'IF(COUNT(C19:C82)=0,"",AVERAGE(C19:C82))' '7'
  Set-Text 'E13' '실제 비활성 / Actual Inactive';Set-Formula 'F13' 'COUNTIF(F19:F82,"무응답")' '7'
  Set-Text 'G13' '측정 소자 / Elements Measured';Set-Formula 'H13' 'COUNT(C19:C82)' '7'
  Set-Text 'A14' '허용 비활성 / Allowed Inactive';Set-Text 'C14' '현재 게인 범위 / Current Gain Spread (dB)';Set-Formula 'D14' 'IF(COUNT(C19:C82)=0,"",MAX(C19:C82)-MIN(C19:C82))' '7'
  Set-Text 'E14' '최대 이전편차 / Max. Previous Deviation (dB)';Set-Formula 'F14' 'IF(COUNT(D19:D82)=0,"",MAX(MAX(D19:D82),-MIN(D19:D82)))' '7'
  Set-Text 'G14' '종합 판정 / Overall Result'
  Set-Formula 'H14' 'IF(COUNT(C19:C82)=0,"미입력",IF(B14="","Level III 기준 확인 필요",IF(OR(COUNTIF(G19:G82,"확인 필요")+COUNTIF(G19:G82,"응답상태 입력")>0,F13>B14,D14>B13),"확인 필요","적합")))' '8'
  Set-Text 'A15' '단일 소자 E-scan으로 각 소자를 순차 선택하고, 매 소자의 반사신호가 약 80% FSH가 되도록 조정한 게인값을 기록하십시오. 현재 소자 간 및 이전 점검값과의 차이는 ±2 dB 이내로 확인하며, 비활성 소자 허용기준은 Level III 승인을 받으십시오. / Using a single-element E-scan, select each element sequentially and record the gain required to set its echo to approximately 80% FSH. Verify current inter-element and previous-check differences within ±2 dB; obtain Level III approval for inactive-element limits.'
  Set-Text 'B18' "기준/이전 게인 (dB)`nBaseline/Previous Gain";Set-Text 'C18' "현재 80% 게인 (dB)`nCurrent Gain at 80% FSH"
  Set-Text 'D18' "이전 대비 편차 (dB)`nDeviation from Previous";Set-Text 'E18' "평균 대비 편차 (dB)`nDeviation from Average"
  Set-Text 'F18' "응답상태`nResponse Status";Set-Text 'G18' "자동판정`nAuto Result";Set-Text 'H18' "비고`nRemarks"
  for($r=19;$r-le82;$r++){
    Set-Formula "D$r" ('IF(OR(B{0}="",C{0}=""),"",C{0}-B{0})' -f $r) '13'
    Set-Formula "E$r" ('IF(OR(C{0}="",$D$13=""),"",C{0}-$D$13)' -f $r) '13'
    Set-Formula "G$r" ('IF(C{0}="","",IF(F{0}="","응답상태 입력",IF(F{0}="정상",IF(OR(AND(B{0}<>"",ABS(D{0})>$B$13),ABS(E{0})>$B$13),"확인 필요","적합"),IF(F{0}="무응답","비활성","확인 필요"))))' -f $r) '11'
  }
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
