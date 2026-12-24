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
  function Set-Number([string]$address,[string]$value){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);if(-not$c){throw "Cell $address not found"};$c.SetAttribute('t','n');$f=$c.SelectSingleNode('x:f',$ns);if($f){[void]$c.RemoveChild($f)};$v=$c.SelectSingleNode('x:v',$ns);if(-not$v){$v=$doc.CreateElement('v',$uri);[void]$c.AppendChild($v)};$v.InnerText=$value}
  function Set-Formula([string]$address,[string]$formula,[string]$style){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);if(-not$c){throw "Formula cell $address not found"};$c.RemoveAttribute('t');$c.SetAttribute('s',$style);$f=$c.SelectSingleNode('x:f',$ns);if(-not$f){$f=$doc.CreateElement('f',$uri);[void]$c.PrependChild($f)};$f.InnerText=$formula;$v=$c.SelectSingleNode('x:v',$ns);if(-not$v){$v=$doc.CreateElement('v',$uri);[void]$c.AppendChild($v)};$v.InnerText=''}
  Set-Text 'A13' '목표 응답 / Target Response (%)';Set-Number 'B13' '80'
  Set-Text 'C13' '허용 감도편차 / Allowed Sensitivity Variation (±dB)'
  Set-Text 'E13' '평균 응답 / Average Response (%)';Set-Formula 'F13' 'IF(COUNT(B19:B82)=0,"",AVERAGE(B19:B82))' '7'
  Set-Text 'G13' '측정 소자 / Elements Measured';Set-Formula 'H13' 'COUNT(B19:B82)' '7'
  Set-Text 'A14' '허용 비활성 / Allowed Inactive';Set-Text 'C14' '실제 비활성 / Actual Inactive';Set-Formula 'D14' 'COUNTIF(F19:F82,"무응답")' '7'
  Set-Text 'E14' '최대 편차 / Max. Deviation (dB)';Set-Formula 'F14' 'IF(COUNT(E19:E82)=0,"",MAX(E19:E82))' '7'
  Set-Text 'G14' '종합 판정 / Overall Result'
  Set-Formula 'H14' 'IF(COUNT(B19:B82)=0,"미입력",IF(OR(D13="",B14=""),"Level III 기준 확인 필요",IF(OR(COUNTIF(G19:G82,"확인 필요")+COUNTIF(G19:G82,"응답상태 입력")>0,D14>B14),"확인 필요","적합")))' '8'
  Set-Text 'A15' '1번 소자를 약 80% FSH로 맞춘 후 게인을 고정하고 1~64번 소자의 응답값(%)을 측정하십시오. 허용 감도편차 및 비활성 소자 수는 담당 Level III 승인값을 입력하십시오. / Set element 1 to approximately 80% FSH, fix the gain, then measure responses (%) for elements 1–64. Enter Level III-approved sensitivity and inactive-element limits.'
  Set-Text 'B18' "응답값 (%)`nResponse (%)";Set-Text 'C18' "평균 응답 (%)`nAverage Response (%)";Set-Text 'D18' "상대감도 편차 (dB)`nSensitivity Deviation";Set-Text 'E18' "절대편차 (dB)`nAbs. Deviation"
  Set-Text 'F18' "응답상태`nResponse Status";Set-Text 'G18' "자동판정`nAuto Result";Set-Text 'H18' "비고`nRemarks"
  for($r=19;$r-le82;$r++){
    $b=$doc.SelectSingleNode("//x:c[@r='B$r']",$ns);$b.SetAttribute('s','12');$b.SetAttribute('t','n')
    $old=$b.SelectSingleNode('x:f',$ns);if($old){[void]$b.RemoveChild($old)};$v=$b.SelectSingleNode('x:v',$ns);if($v){$v.InnerText=''}
    Set-Formula "C$r" 'IF(COUNT($B$19:$B$82)=0,"",AVERAGE($B$19:$B$82))' '13'
    Set-Formula "D$r" ('IF(OR(B{0}="",C{0}="",B{0}<=0,C{0}<=0),"",20*LOG10(B{0}/C{0}))' -f $r) '13'
    Set-Formula "E$r" ('IF(D{0}="","",ABS(D{0}))' -f $r) '13'
    Set-Formula "G$r" ('IF(B{0}="","",IF(F{0}="","응답상태 입력",IF(F{0}="정상",IF(E{0}<=$D$13,"적합","확인 필요"),IF(F{0}="무응답","비활성","확인 필요"))))' -f $r) '11'
  }
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
