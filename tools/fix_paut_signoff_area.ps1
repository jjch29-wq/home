param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml');$reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd();$reader.Dispose();$ns=[Xml.XmlNamespaceManager]::new($doc.NameTable);$ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $labels=@{'A90'="점검자`nExaminer";'D90'="서명`nSignature";'E90'="검토자 (Level II/III)`nReviewer";'A91'="승인자 (Level III)`nApprover";'D91'="서명`nSignature";'E91'="승인일`nApproval Date"}
  foreach($a in $labels.Keys){$c=$doc.SelectSingleNode("//x:c[@r='$a']",$ns);$c.SetAttribute('s','17');$c.SelectSingleNode('x:is/x:t',$ns).InnerText=$labels[$a]}
  foreach($r in '90','91'){$row=$doc.SelectSingleNode("//x:row[@r='$r']",$ns);$row.SetAttribute('ht','44');$row.SetAttribute('customHeight','1')}
  $merge=$doc.SelectSingleNode('//x:mergeCell[@ref="F90:G90"]',$ns);if($merge){$merge.SetAttribute('ref','F90:H90')}
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
