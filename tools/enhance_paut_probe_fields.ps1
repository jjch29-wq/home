param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml')
  $reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd();$reader.Dispose()
  $uri='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable);$ns.AddNamespace('x',$uri)
  function Add-Cell([xml]$d,[Xml.XmlElement]$row,[string]$address,[string]$style,[string]$text,[bool]$isLabel){
    $c=$d.CreateElement('c',$uri);$c.SetAttribute('r',$address);$c.SetAttribute('s',$style)
    if($isLabel){$c.SetAttribute('t','inlineStr');$is=$d.CreateElement('is',$uri);$t=$d.CreateElement('t',$uri);$t.InnerText=$text;[void]$is.AppendChild($t);[void]$c.AppendChild($is)}else{$c.SetAttribute('t','n')}
    [void]$row.AppendChild($c)
  }
  $sheetData=$doc.SelectSingleNode('//x:sheetData',$ns);$row18=$doc.SelectSingleNode('//x:row[@r="18"]',$ns)
  $row16=$doc.CreateElement('row',$uri);$row16.SetAttribute('r','16');$row16.SetAttribute('ht','38');$row16.SetAttribute('customHeight','1')
  Add-Cell $doc $row16 'A16' '2' '탐촉자 제조사 / Probe Manufacturer' $true
  foreach($a in 'B16','C16','D16'){Add-Cell $doc $row16 $a '3' '' $false}
  Add-Cell $doc $row16 'E16' '2' '프로브 형식 / Probe Type' $true
  foreach($a in 'F16','G16','H16'){Add-Cell $doc $row16 $a '3' '' $false}
  $row17=$doc.CreateElement('row',$uri);$row17.SetAttribute('r','17');$row17.SetAttribute('ht','42');$row17.SetAttribute('customHeight','1')
  Add-Cell $doc $row17 'A17' '2' '소자 W×L/면적 / Element W×L/Area' $true
  foreach($a in 'B17','C17','D17'){Add-Cell $doc $row17 $a '3' '' $false}
  Add-Cell $doc $row17 'E17' '2' '검사자 자격 / Examiner Qualification' $true
  foreach($a in 'F17','G17','H17'){Add-Cell $doc $row17 $a '3' '' $false}
  [void]$sheetData.InsertBefore($row16,$row18);[void]$sheetData.InsertBefore($row17,$row18)
  $labels=@{
    'A13'='적용 허용 게인 편차 / Applicable Gain Tolerance (±dB)'
    'A84'='근거 / References: SIS H 264 KI Rev.0, 5.1.4 Determination of Phased Array Element Activity (pp. 24–25); ISO 18563-2 (applicable edition and clause to be confirmed). 개별 소자 응답은 이전 평가 및 승인된 허용편차 기준으로 확인한다. / Verify each element response against the previous assessment and the approved tolerance.'
  }
  foreach($address in $labels.Keys){$t=$doc.SelectSingleNode("//x:c[@r='$address']/x:is/x:t",$ns);$t.InnerText=$labels[$address]}
  $merges=$doc.SelectSingleNode('//x:mergeCells',$ns)
  foreach($ref in 'B16:D16','F16:H16','B17:D17','F17:H17'){$m=$doc.CreateElement('mergeCell',$uri);$m.SetAttribute('ref',$ref);[void]$merges.AppendChild($m)}
  $merges.SetAttribute('count',[string]$merges.ChildNodes.Count)
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal)
  $writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
