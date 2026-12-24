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
  $view=$doc.SelectSingleNode('//x:sheetView',$ns);$view.RemoveAttribute('view');$view.SetAttribute('zoomScale','90');$view.SetAttribute('zoomScaleNormal','90')
  $margins=$doc.SelectSingleNode('//x:pageMargins',$ns);$margins.SetAttribute('left','0.12');$margins.SetAttribute('right','0.12');$margins.SetAttribute('top','0.20');$margins.SetAttribute('bottom','0.25');$margins.SetAttribute('header','0.10');$margins.SetAttribute('footer','0.10')
  $setup=$doc.SelectSingleNode('//x:pageSetup',$ns);$setup.SetAttribute('orientation','landscape');$setup.SetAttribute('paperSize','9');$setup.SetAttribute('fitToWidth','1');$setup.SetAttribute('fitToHeight','0')
  $footer=$doc.SelectSingleNode('//x:headerFooter/x:oddFooter',$ns);$footer.InnerText='&CPage &P / &N'
  $breaks=$doc.SelectSingleNode('//x:rowBreaks',$ns);while($breaks.HasChildNodes){[void]$breaks.RemoveChild($breaks.FirstChild)};$breaks.SetAttribute('count','2');$breaks.SetAttribute('manualBreakCount','2')
  foreach($id in '17','50'){$b=$doc.CreateElement('brk',$uri);$b.SetAttribute('id',$id);$b.SetAttribute('min','0');$b.SetAttribute('max','16383');$b.SetAttribute('man','1');[void]$breaks.AppendChild($b)}
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
