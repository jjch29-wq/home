param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml');$reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd();$reader.Dispose();$ns=[Xml.XmlNamespaceManager]::new($doc.NameTable);$ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $heights=@{'4'='38';'5'='38';'6'='38';'7'='38';'8'='38';'9'='38';'10'='38';'13'='52';'14'='52';'15'='48';'16'='42';'17'='48'}
  foreach($r in $heights.Keys){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht',$heights[$r]);$row.SetAttribute('customHeight','1')}
  $labels=@{'A17'="소자 W×L/면적`nElement W×L/Area";'E17'="검사자 자격`nQualification"}
  foreach($a in $labels.Keys){$c=$doc.SelectSingleNode("//x:c[@r='$a']",$ns);$c.SetAttribute('s','5');$t=$c.SelectSingleNode('x:is/x:t',$ns);$t.InnerText=$labels[$a]}
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
