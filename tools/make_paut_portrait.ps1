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
  $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable)
  $ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $setup=$doc.SelectSingleNode('//x:pageSetup',$ns)
  $setup.SetAttribute('orientation','portrait');$setup.SetAttribute('paperSize','9')
  $setup.SetAttribute('fitToWidth','1');$setup.SetAttribute('fitToHeight','2')
  $margins=$doc.SelectSingleNode('//x:pageMargins',$ns)
  $margins.SetAttribute('left','0.18');$margins.SetAttribute('right','0.18')
  $margins.SetAttribute('top','0.25');$margins.SetAttribute('bottom','0.25')
  $widths=@('13','16','16','11','14','12','16','18')
  $cols=$doc.SelectNodes('//x:cols/x:col',$ns)
  for($i=0;$i -lt [Math]::Min($cols.Count,$widths.Count);$i++){$cols[$i].SetAttribute('width',$widths[$i]);$cols[$i].SetAttribute('customWidth','1')}
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal)
  $writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
