param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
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
    while($cell.HasChildNodes){[void]$cell.RemoveChild($cell.FirstChild)}
    $cell.SetAttribute('t','inlineStr')
    $inline=$doc.CreateElement('is',$uri); $text=$doc.CreateElement('t',$uri); $text.InnerText=$Value
    [void]$inline.AppendChild($text); [void]$cell.AppendChild($inline)
  }
  function Set-Number([string]$Address,[string]$Value) {
    $cell=$doc.SelectSingleNode("//x:c[@r='$Address']",$ns)
    while($cell.HasChildNodes){[void]$cell.RemoveChild($cell.FirstChild)}
    $cell.SetAttribute('t','n'); $number=$doc.CreateElement('v',$uri); $number.InnerText=$Value
    [void]$cell.AppendChild($number)
  }
  $inspectionBefore=[string]([char]0xAC80)+[char]0xC0AC+' '+[char]0xC804
  Set-Text 'B4' 'RUWAIS LNG Project'
  Set-Text 'F4' 'SIS H 264 KI Rev.0'
  Set-Text 'B9' 'IIW Block (25 mm section)'
  Set-Text 'B11' $inspectionBefore
  Set-Number 'H7' '64'
  Set-Number 'B13' '2'
  $entry.Delete()
  $newEntry=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal)
  $writer=[IO.StreamWriter]::new($newEntry.Open(),[Text.UTF8Encoding]::new($false)); $doc.Save($writer); $writer.Dispose()
} finally { $zip.Dispose() }
Write-Output $Destination
