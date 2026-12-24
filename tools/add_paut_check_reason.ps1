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
  $row=$doc.SelectSingleNode('//x:row[@r="11"]',$ns)
  if(-not$row){$row=$doc.CreateElement('row',$uri);$row.SetAttribute('r','11');$row12=$doc.SelectSingleNode('//x:row[@r="12"]',$ns);[void]$row12.ParentNode.InsertBefore($row,$row12)}
  $row.SetAttribute('ht','38');$row.SetAttribute('customHeight','1')
  while($row.HasChildNodes){[void]$row.RemoveChild($row.FirstChild)}
  function Add-Cell([string]$address,[string]$style,[string]$text,[bool]$label){$c=$doc.CreateElement('c',$uri);$c.SetAttribute('r',$address);$c.SetAttribute('s',$style);if($label){$c.SetAttribute('t','inlineStr');$is=$doc.CreateElement('is',$uri);$t=$doc.CreateElement('t',$uri);$t.InnerText=$text;[void]$is.AppendChild($t);[void]$c.AppendChild($is)}else{$c.SetAttribute('t','n')};[void]$row.AppendChild($c)}
  Add-Cell 'A11' '2' '점검 사유 / Reason for Check' $true
  foreach($a in 'B11','C11','D11','E11','F11','G11','H11'){Add-Cell $a '3' '' $false}
  $merges=$doc.SelectSingleNode('//x:mergeCells',$ns);$m=$doc.CreateElement('mergeCell',$uri);$m.SetAttribute('ref','B11:H11');[void]$merges.AppendChild($m);$merges.SetAttribute('count',[string]$merges.ChildNodes.Count)
  $validations=$doc.SelectSingleNode('//x:dataValidations',$ns);$dv=$doc.CreateElement('dataValidation',$uri);$dv.SetAttribute('sqref','B11');$dv.SetAttribute('showDropDown','0');$dv.SetAttribute('showInputMessage','1');$dv.SetAttribute('showErrorMessage','1');$dv.SetAttribute('allowBlank','1');$dv.SetAttribute('type','list')
  $formula=$doc.CreateElement('formula1',$uri);$formula.InnerText='"최초,검사 전,정기,구성 변경,이상 확인,종료 확인"';[void]$dv.AppendChild($formula);[void]$validations.AppendChild($dv);$validations.SetAttribute('count',[string]$validations.ChildNodes.Count)
  $entry.Delete();$new=$zip.CreateEntry('xl/worksheets/sheet1.xml',[IO.Compression.CompressionLevel]::Optimal);$writer=[IO.StreamWriter]::new($new.Open(),[Text.UTF8Encoding]::new($false));$doc.Save($writer);$writer.Dispose()
}finally{$zip.Dispose()}
Write-Output $Destination
