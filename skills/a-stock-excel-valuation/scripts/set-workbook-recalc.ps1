param(
  [string]$Path = "C:\Users\Administrator\Desktop\投资分析\华天科技分析.xlsx"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
try {
  $entry = $zip.GetEntry("xl/workbook.xml")
  $stream = $entry.Open()
  $reader = [IO.StreamReader]::new($stream, [Text.Encoding]::UTF8)
  $xmlText = $reader.ReadToEnd()
  $reader.Dispose()
  $stream.Dispose()
  [xml]$doc = $xmlText
  $ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  $calcPr = $doc.GetElementsByTagName("calcPr", $ns)[0]
  if ($null -eq $calcPr) {
    $calcPr = $doc.CreateElement("calcPr", $ns)
    [void]$doc.DocumentElement.AppendChild($calcPr)
  }
  $calcPr.SetAttribute("calcMode", "auto")
  $calcPr.SetAttribute("fullCalcOnLoad", "1")
  $calcPr.SetAttribute("forceFullCalc", "1")
  $entry.Delete()
  $entry = $zip.CreateEntry("xl/workbook.xml")
  $stream = $entry.Open()
  $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($false))
  $writer.Write($doc.OuterXml)
  $writer.Dispose()
  $stream.Dispose()
}
finally {
  $zip.Dispose()
}
