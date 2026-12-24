param(
  [Parameter(Mandatory=$true)][string]$Source,
  [Parameter(Mandatory=$true)][string]$Destination
)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try {
  $uri='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml')
  $reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd(); $reader.Dispose()
  $ns=[Xml.XmlNamespaceManager]::new($doc.NameTable); $ns.AddNamespace('x',$uri)
  function Set-Text([string]$Address,[string]$Value) {
    $cell=$doc.SelectSingleNode("//x:c[@r='$Address']",$ns)
    if(-not $cell){ throw "Cell not found: $Address" }
    while($cell.HasChildNodes){[void]$cell.RemoveChild($cell.FirstChild)}
    $cell.SetAttribute('t','inlineStr')
    $inline=$doc.CreateElement('is',$uri)
    $text=$doc.CreateElement('t',$uri); $text.InnerText=$Value
    [void]$inline.AppendChild($text); [void]$cell.AppendChild($inline)
  }
  Set-Text 'B6' 'OMNISCAN X3 (64:128PR)'
  Set-Text 'F6' 'QC-0093084'
  Set-Text 'B7' '5L64-A2'
  Set-Text 'D7' 'S1599'
  Set-Text 'F7' '5 MHz'
  Set-Text 'B8' 'SA2-N55S-IHC'
  $entry.Delete()
  $newEntry=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal)
  $writer=[IO.StreamWriter]::new($newEntry.Open(),[Text.UTF8Encoding]::new($false))
  $doc.Save($writer); $writer.Dispose()
} finally { $zip.Dispose() }
Write-Output $Destination
