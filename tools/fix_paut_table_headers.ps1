param([Parameter(Mandatory=$true)][string]$Source,[Parameter(Mandatory=$true)][string]$Destination)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Source -Destination $Destination -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip=[IO.Compression.ZipFile]::Open($Destination,[IO.Compression.ZipArchiveMode]::Update)
try{
  $entry=$zip.GetEntry('xl/worksheets/sheet1.xml');$reader=[IO.StreamReader]::new($entry.Open(),[Text.Encoding]::UTF8)
  [xml]$doc=$reader.ReadToEnd();$reader.Dispose();$ns=[Xml.XmlNamespaceManager]::new($doc.NameTable);$ns.AddNamespace('x','http://schemas.openxmlformats.org/spreadsheetml/2006/main')
  $labels=@{'B18'="기준/이전 게인 (dB)`nBaseline/Previous Gain";'C18'="현재 80% 게인 (dB)`nGain at 80% FSH";'D18'="이전 대비 편차 (dB)`nPrev. Deviation";'E18'="평균 대비 편차 (dB)`nAvg. Deviation";'F18'="응답상태`nResponse Status";'G18'="자동판정`nAuto Result";'H18'="비고`nRemarks"}
  foreach($a in $labels.Keys){$c=$doc.SelectSingleNode("//x:c[@r='$a']",$ns);$c.SelectSingleNode('x:is/x:t',$ns).InnerText=$labels[$a]}
  $row=$doc.SelectSingleNode('//x:row[@r="18"]',$ns);$row.SetAttribute('ht','50');$row.SetAttribute('customHeight','1')
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
