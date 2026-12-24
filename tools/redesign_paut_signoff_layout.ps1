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
  function Set-Label([string]$address,[string]$text){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);while($c.HasChildNodes){[void]$c.RemoveChild($c.FirstChild)};$c.SetAttribute('s','17');$c.SetAttribute('t','inlineStr');$is=$doc.CreateElement('is',$uri);$t=$doc.CreateElement('t',$uri);$t.InnerText=$text;[void]$is.AppendChild($t);[void]$c.AppendChild($is)}
  function Set-Blank([string]$address,[string]$style){$c=$doc.SelectSingleNode("//x:c[@r='$address']",$ns);while($c.HasChildNodes){[void]$c.RemoveChild($c.FirstChild)};$c.SetAttribute('s',$style);$c.SetAttribute('t','n')}
  Set-Label 'A90' '점검자 성명/서명 / Examiner Name/Signature';Set-Label 'E90' '검토자 성명/서명 / Reviewer (Level II/III)'
  Set-Label 'A91' '승인자 성명/서명 / Approver (Level III)';Set-Label 'E91' '승인일 / Approval Date'
  foreach($a in 'B90','B91','F90','F91'){Set-Blank $a '17'}
  foreach($a in 'C90','G90','C91','G91'){Set-Blank $a '21'}
  foreach($a in 'D90','H90','D91','H91'){Set-Blank $a '22'}
  foreach($r in '90','91'){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','42');$row.SetAttribute('customHeight','1')}
  $merges=$doc.SelectSingleNode('//x:mergeCells',$ns)
  foreach($m in @($merges.SelectNodes('x:mergeCell',$ns))){if($m.ref-match'^(B90:C90|F90:H90|B91:C91|F91:H91)$'){[void]$merges.RemoveChild($m)}}
  foreach($ref in 'A90:B90','C90:D90','E90:F90','G90:H90','A91:B91','C91:D91','E91:F91','G91:H91'){$m=$doc.CreateElement('mergeCell',$uri);$m.SetAttribute('ref',$ref);[void]$merges.AppendChild($m)}
  $merges.SetAttribute('count',[string]$merges.ChildNodes.Count)
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
