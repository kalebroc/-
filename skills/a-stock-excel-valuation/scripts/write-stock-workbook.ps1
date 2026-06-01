param(
  [string]$Source = "C:\Users\Administrator\Desktop\投资分析\宁德时代分析.xlsx",
  [string]$Data = "C:\Users\Administrator\Desktop\投资分析\tools\huatian-data.json",
  [string]$Target = "C:\Users\Administrator\Desktop\投资分析\华天科技分析.xlsx",
  [string]$CompanyName = ""
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$culture = [System.Globalization.CultureInfo]::InvariantCulture
$ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

function NumText($value) {
  if ($null -eq $value) { return "" }
  return [Convert]::ToString([double]$value, $culture)
}

function Read-ZipEntry($zip, $name) {
  $entry = $zip.GetEntry($name)
  if ($null -eq $entry) { throw "Missing zip entry $name" }
  $stream = $entry.Open()
  try {
    $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8)
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
  } finally { $stream.Dispose() }
}

function Write-ZipEntry($zip, $name, $text) {
  $old = $zip.GetEntry($name)
  if ($old) { $old.Delete() }
  $entry = $zip.CreateEntry($name)
  $stream = $entry.Open()
  try {
    $writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false))
    try { $writer.Write($text) } finally { $writer.Dispose() }
  } finally { $stream.Dispose() }
}

function Copy-SharedFile($from, $to) {
  $inStream = [System.IO.File]::Open($from, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  try {
    $outStream = [System.IO.File]::Open($to, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try { $inStream.CopyTo($outStream) } finally { $outStream.Dispose() }
  }
  finally {
    $inStream.Dispose()
  }
}

function Get-OrCreateRow($doc, $rowNum) {
  $sheetData = $doc.GetElementsByTagName("sheetData", $ns)[0]
  $row = $null
  foreach ($r in $sheetData.GetElementsByTagName("row", $ns)) {
    if ($r.GetAttribute("r") -eq [string]$rowNum) { $row = $r; break }
  }
  if ($row) { return $row }
  $row = $doc.CreateElement("row", $ns)
  $row.SetAttribute("r", [string]$rowNum)
  [void]$sheetData.AppendChild($row)
  return $row
}

function Get-OrCreateCell($doc, $coord) {
  if ($coord -notmatch "^([A-Z]+)([0-9]+)$") { throw "Bad cell coordinate $coord" }
  $rowNum = [int]$Matches[2]
  $row = Get-OrCreateRow $doc $rowNum
  foreach ($c in $row.GetElementsByTagName("c", $ns)) {
    if ($c.GetAttribute("r") -eq $coord) { return $c }
  }
  $cell = $doc.CreateElement("c", $ns)
  $cell.SetAttribute("r", $coord)
  [void]$row.AppendChild($cell)
  return $cell
}

function Remove-CellPayload($cell, [bool]$keepFormula) {
  $remove = @()
  foreach ($child in $cell.ChildNodes) {
    if ($child.LocalName -eq "v" -or $child.LocalName -eq "is" -or (!$keepFormula -and $child.LocalName -eq "f")) {
      $remove += $child
    }
  }
  foreach ($node in $remove) { [void]$cell.RemoveChild($node) }
}

function Set-CellNumber($doc, $coord, $value, $styleId, [bool]$keepFormula = $false) {
  $cell = Get-OrCreateCell $doc $coord
  Remove-CellPayload $cell $keepFormula
  $cell.RemoveAttribute("t")
  if ($styleId -ne $null) { $cell.SetAttribute("s", [string]$styleId) }
  $v = $doc.CreateElement("v", $ns)
  $v.InnerText = NumText $value
  [void]$cell.AppendChild($v)
}

function Set-CellText($doc, $coord, $text, $styleId) {
  $cell = Get-OrCreateCell $doc $coord
  Remove-CellPayload $cell $false
  $cell.SetAttribute("t", "inlineStr")
  if ($styleId -ne $null) { $cell.SetAttribute("s", [string]$styleId) }
  $is = $doc.CreateElement("is", $ns)
  $t = $doc.CreateElement("t", $ns)
  $t.InnerText = [string]$text
  if (($text -match "^\s") -or ($text -match "\s$")) {
    $t.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve")
  }
  [void]$is.AppendChild($t)
  [void]$cell.AppendChild($is)
}

function Set-CellBlank($doc, $coord, $styleId) {
  $cell = Get-OrCreateCell $doc $coord
  Remove-CellPayload $cell $false
  $cell.RemoveAttribute("t")
  if ($styleId -ne $null) { $cell.SetAttribute("s", [string]$styleId) }
}

function Set-CellFormula($doc, $coord, $formula, $cached, $styleId) {
  $cell = Get-OrCreateCell $doc $coord
  Remove-CellPayload $cell $false
  $cell.RemoveAttribute("t")
  if ($styleId -ne $null) { $cell.SetAttribute("s", [string]$styleId) }
  $f = $doc.CreateElement("f", $ns)
  $f.InnerText = $formula
  $v = $doc.CreateElement("v", $ns)
  $v.InnerText = NumText $cached
  [void]$cell.AppendChild($f)
  [void]$cell.AppendChild($v)
}

function Set-Dimension($doc, $ref) {
  $dimension = $doc.GetElementsByTagName("dimension", $ns)[0]
  if ($dimension) { $dimension.SetAttribute("ref", $ref) }
}

function New-RedStyleFactory($stylesDoc) {
  $fonts = $stylesDoc.GetElementsByTagName("fonts", $ns)[0]
  $cellXfs = $stylesDoc.GetElementsByTagName("cellXfs", $ns)[0]
  $fontList = $stylesDoc.GetElementsByTagName("font", $ns)
  $xfList = $cellXfs.GetElementsByTagName("xf", $ns)
  $map = @{}

  return {
    param([int]$baseStyle)
    if ($map.ContainsKey($baseStyle)) { return $map[$baseStyle] }
    $baseXf = $xfList[$baseStyle]
    if ($null -eq $baseXf) { $baseXf = $xfList[0] }
    $fontId = 0
    if ($baseXf.HasAttribute("fontId")) { $fontId = [int]$baseXf.GetAttribute("fontId") }
    $baseFont = $fontList[$fontId]
    if ($null -eq $baseFont) { $baseFont = $fontList[0] }

    $newFont = $baseFont.CloneNode($true)
    foreach ($color in @($newFont.GetElementsByTagName("color", $ns))) {
      [void]$newFont.RemoveChild($color)
    }
    $red = $stylesDoc.CreateElement("color", $ns)
    $red.SetAttribute("rgb", "FFFF0000")
    [void]$newFont.AppendChild($red)
    [void]$fonts.AppendChild($newFont)
    $newFontId = [int]$fonts.GetAttribute("count")
    $fonts.SetAttribute("count", [string]($newFontId + 1))

    $newXf = $baseXf.CloneNode($true)
    $newXf.SetAttribute("fontId", [string]$newFontId)
    $newXf.SetAttribute("applyFont", "1")
    [void]$cellXfs.AppendChild($newXf)
    $newStyleId = [int]$cellXfs.GetAttribute("count")
    $cellXfs.SetAttribute("count", [string]($newStyleId + 1))
    $map[$baseStyle] = $newStyleId
    return $newStyleId
  }.GetNewClosure()
}

function Get-BaseStyle($doc, $coord) {
  $cell = Get-OrCreateCell $doc $coord
  if ($cell.HasAttribute("s")) { return [int]$cell.GetAttribute("s") }
  return 0
}

function Get-CachedNumber($doc, $coord) {
  $cell = Get-OrCreateCell $doc $coord
  $v = $cell.GetElementsByTagName("v", $ns) | Select-Object -First 1
  if ($null -eq $v -or [string]::IsNullOrWhiteSpace($v.InnerText)) { return $null }
  return [double]::Parse($v.InnerText, $culture)
}

$dataObj = Get-Content -LiteralPath $Data -Raw -Encoding UTF8 | ConvertFrom-Json
if ([string]::IsNullOrWhiteSpace($CompanyName)) { $CompanyName = [string]$dataObj.company }
try {
  Copy-Item -LiteralPath $Source -Destination $Target -Force
}
catch {
  Write-Warning "Source workbook is locked; copying it with shared read access."
  Copy-SharedFile $Source $Target
}

$zip = [System.IO.Compression.ZipFile]::Open($Target, [System.IO.Compression.ZipArchiveMode]::Update)
try {
  function Get-WorksheetPathByName($sheetName) {
    [xml]$workbookDoc = Read-ZipEntry $zip "xl/workbook.xml"
    [xml]$relsDoc = Read-ZipEntry $zip "xl/_rels/workbook.xml.rels"
    $wbNs = [System.Xml.XmlNamespaceManager]::new($workbookDoc.NameTable)
    $wbNs.AddNamespace("x", $ns)
    $sheetNode = $workbookDoc.SelectSingleNode("//x:sheet[@name='$sheetName']", $wbNs)
    if ($null -eq $sheetNode) { throw "Missing worksheet named $sheetName" }
    $rid = $sheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $relsNs = [System.Xml.XmlNamespaceManager]::new($relsDoc.NameTable)
    $relsNs.AddNamespace("r", "http://schemas.openxmlformats.org/package/2006/relationships")
    $relNode = $relsDoc.SelectSingleNode("//r:Relationship[@Id='$rid']", $relsNs)
    if ($null -eq $relNode) { throw "Missing relationship $rid for worksheet $sheetName" }
    $targetName = $relNode.GetAttribute("Target")
    if ($targetName.StartsWith("/")) { return $targetName.TrimStart("/") }
    return "xl/" + $targetName
  }

  $sheet1Path = Get-WorksheetPathByName "月度数据"
  $sheet2Path = Get-WorksheetPathByName "季度财报"
  $sheet4Path = Get-WorksheetPathByName "结论分析"

  [xml]$styles = Read-ZipEntry $zip "xl/styles.xml"
  [xml]$sheet1 = Read-ZipEntry $zip $sheet1Path
  [xml]$sheet2 = Read-ZipEntry $zip $sheet2Path
  [xml]$sheet4 = Read-ZipEntry $zip $sheet4Path

  $redStyle = New-RedStyleFactory $styles

  function Red($doc, $coord) {
    $base = Get-BaseStyle $doc $coord
    return (& $redStyle $base)
  }

  $cols = @("F","G","H","I","J","K","L","M","N","O")
  $props = @("revenue","parentProfit","deductProfit","netMargin","grossMargin","operatingCost","sellingExpense","rdExpense","accountsReceivable","inventory")

  Set-CellText $sheet1 "P1" "使用报告期/映射说明" (Red $sheet1 "P1")
  Set-CellText $sheet1 "Q1" "PE TTM（披露日/总市值）" (Red $sheet1 "Q1")
  Set-CellText $sheet1 "R1" "PE均值（近3年）" (Red $sheet1 "R1")
  Set-CellText $sheet1 "S1" "PE标准差（近3年）" (Red $sheet1 "S1")
  Set-CellText $sheet1 "T1" "PE高值（+1σ）" (Red $sheet1 "T1")
  Set-CellText $sheet1 "U1" "PE高值（+0.5σ）" (Red $sheet1 "U1")
  Set-CellText $sheet1 "V1" "PE低值（-1σ）" (Red $sheet1 "V1")
  Set-CellText $sheet1 "W1" "PE低值（-0.5σ）" (Red $sheet1 "W1")
  Set-CellText $sheet1 "X1" "PE分位值" (Red $sheet1 "X1")
  Set-CellText $sheet1 "Y1" "PS TTM（披露日/总市值）" (Red $sheet1 "Y1")
  Set-CellText $sheet1 "Z1" "PS均值（近3年）" (Red $sheet1 "Z1")
  Set-CellText $sheet1 "AA1" "PS标准差（近3年）" (Red $sheet1 "AA1")
  Set-CellText $sheet1 "AB1" "PS高值（+1σ）" (Red $sheet1 "AB1")
  Set-CellText $sheet1 "AC1" "PS高值（+0.5σ）" (Red $sheet1 "AC1")
  Set-CellText $sheet1 "AD1" "PS低值（-1σ）" (Red $sheet1 "AD1")
  Set-CellText $sheet1 "AE1" "PS低值（-0.5σ）" (Red $sheet1 "AE1")
  Set-CellText $sheet1 "AF1" "PS分位值" (Red $sheet1 "AF1")
  for ($i = 0; $i -lt $dataObj.monthlyRows.Count; $i++) {
    $r = $i + 2
    $m = $dataObj.monthlyRows[$i]
    Set-CellNumber $sheet1 "A$r" $m.rowSerial (Red $sheet1 "A$r")
    Set-CellNumber $sheet1 "B$r" $m.closeSerial (Red $sheet1 "B$r")
    Set-CellNumber $sheet1 "C$r" $m.close (Red $sheet1 "C$r")
    Set-CellNumber $sheet1 "D$r" $m.totalShares (Red $sheet1 "D$r")
    Set-CellFormula $sheet1 "E$r" "D$r*C$r" $m.totalMarketCap (Red $sheet1 "E$r")
    for ($j = 0; $j -lt $cols.Count; $j++) {
      Set-CellNumber $sheet1 "$($cols[$j])$r" $m.($props[$j]) (Red $sheet1 "$($cols[$j])$r")
    }
    Set-CellText $sheet1 "P$r" $m.mappingNote (Red $sheet1 "P$r")
    if ($null -ne $m.peTtmDisclosure) {
      Set-CellNumber $sheet1 "Q$r" $m.peTtmDisclosure (Red $sheet1 "Q$r")
    }
    Set-CellFormula $sheet1 "R$r" "AVERAGE(`$Q`$2:`$Q`$37)" $m.peMean3Y (Red $sheet1 "R$r")
    Set-CellFormula $sheet1 "S$r" "_xlfn.STDEV.P(`$Q`$2:`$Q`$37)" $m.peStd3Y (Red $sheet1 "S$r")
    Set-CellFormula $sheet1 "T$r" "R$r+S$r" ($m.peMean3Y + $m.peStd3Y) (Red $sheet1 "T$r")
    Set-CellFormula $sheet1 "U$r" "R$r+0.5*S$r" ($m.peMean3Y + $m.peStd3Y * 0.5) (Red $sheet1 "U$r")
    Set-CellFormula $sheet1 "V$r" "R$r-S$r" ($m.peMean3Y - $m.peStd3Y) (Red $sheet1 "V$r")
    Set-CellFormula $sheet1 "W$r" "R$r-0.5*S$r" ($m.peMean3Y - $m.peStd3Y * 0.5) (Red $sheet1 "W$r")
    Set-CellFormula $sheet1 "X$r" "PERCENTRANK(`$Q`$2:`$Q`$37,Q$r)" $m.pePercentile3Y (Red $sheet1 "X$r")
    if ($null -ne $m.psTtmDisclosure) {
      Set-CellNumber $sheet1 "Y$r" $m.psTtmDisclosure (Red $sheet1 "Y$r")
    }
    Set-CellFormula $sheet1 "Z$r" "AVERAGE(`$Y`$2:`$Y`$37)" $m.psMean3Y (Red $sheet1 "Z$r")
    Set-CellFormula $sheet1 "AA$r" "_xlfn.STDEV.P(`$Y`$2:`$Y`$37)" $m.psStd3Y (Red $sheet1 "AA$r")
    Set-CellFormula $sheet1 "AB$r" "Z$r+AA$r" ($m.psMean3Y + $m.psStd3Y) (Red $sheet1 "AB$r")
    Set-CellFormula $sheet1 "AC$r" "Z$r+0.5*AA$r" ($m.psMean3Y + $m.psStd3Y * 0.5) (Red $sheet1 "AC$r")
    Set-CellFormula $sheet1 "AD$r" "Z$r-AA$r" ($m.psMean3Y - $m.psStd3Y) (Red $sheet1 "AD$r")
    Set-CellFormula $sheet1 "AE$r" "Z$r-0.5*AA$r" ($m.psMean3Y - $m.psStd3Y * 0.5) (Red $sheet1 "AE$r")
    Set-CellFormula $sheet1 "AF$r" "PERCENTRANK(`$Y`$2:`$Y`$37,Y$r)" $m.psPercentile3Y (Red $sheet1 "AF$r")
  }

  for ($i = 0; $i -lt $dataObj.quarterRows.Count; $i++) {
    $r = $i + 2
    $q = $dataObj.quarterRows[$i]
    Set-CellNumber $sheet2 "A$r" $q.rowSerial (Red $sheet2 "A$r")
    Set-CellNumber $sheet2 "B$r" $q.closeSerial (Red $sheet2 "B$r")
    Set-CellNumber $sheet2 "C$r" $q.close (Red $sheet2 "C$r")
    Set-CellNumber $sheet2 "D$r" $q.totalShares (Red $sheet2 "D$r")
    Set-CellFormula $sheet2 "E$r" "D$r*C$r" $q.totalMarketCap (Red $sheet2 "E$r")
    for ($j = 0; $j -lt $cols.Count; $j++) {
      Set-CellNumber $sheet2 "$($cols[$j])$r" $q.($props[$j]) (Red $sheet2 "$($cols[$j])$r")
    }
  }

  Set-CellText $sheet2 "P1" "PE TTM" (Red $sheet2 "P1")
  Set-CellText $sheet2 "Q1" "PE均值" (Red $sheet2 "Q1")
  Set-CellText $sheet2 "R1" "PE标准差" (Red $sheet2 "R1")
  Set-CellText $sheet2 "S1" "PE高值（+1σ）" (Red $sheet2 "S1")
  Set-CellText $sheet2 "T1" "PE高值（+0.5σ）" (Red $sheet2 "T1")
  Set-CellText $sheet2 "U1" "PE低值（-1σ）" (Red $sheet2 "U1")
  Set-CellText $sheet2 "V1" "PE低值（-0.5σ）" (Red $sheet2 "V1")
  Set-CellText $sheet2 "W1" "PE分位值" (Red $sheet2 "W1")
  Set-CellText $sheet2 "X1" "PS TTM" (Red $sheet2 "X1")
  Set-CellText $sheet2 "Y1" "PS均值" (Red $sheet2 "Y1")
  Set-CellText $sheet2 "Z1" "PS标准差" (Red $sheet2 "Z1")
  Set-CellText $sheet2 "AA1" "PS高值（+1σ）" (Red $sheet2 "AA1")
  Set-CellText $sheet2 "AB1" "PS高值（+0.5σ）" (Red $sheet2 "AB1")
  Set-CellText $sheet2 "AC1" "PS低值（-1σ）" (Red $sheet2 "AC1")
  Set-CellText $sheet2 "AD1" "PS低值（-0.5σ）" (Red $sheet2 "AD1")
  Set-CellText $sheet2 "AE1" "PS分位值" (Red $sheet2 "AE1")
  for ($i = 0; $i -lt $dataObj.quarterRows.Count; $i++) {
    $r = $i + 2
    $q = $dataObj.quarterRows[$i]
    $r3 = $r + 3
    if ($null -ne $q.peTtmQuarter) {
      Set-CellFormula $sheet2 "P$r" "E$r/SUM(G${r}:G${r3})" $q.peTtmQuarter (Red $sheet2 "P$r")
    }
    Set-CellFormula $sheet2 "Q$r" "AVERAGEIFS(`$P`$2:`$P`$14,`$A`$2:`$A`$14,"">=""&EDATE(A$r,-37))" $q.peMean3Y (Red $sheet2 "Q$r")
    Set-CellFormula $sheet2 "R$r" "_xlfn.STDEV.P(`$P`$2:`$P`$14)" $q.peStd3Y (Red $sheet2 "R$r")
    Set-CellFormula $sheet2 "S$r" "Q$r+R$r" ($q.peMean3Y + $q.peStd3Y) (Red $sheet2 "S$r")
    Set-CellFormula $sheet2 "T$r" "Q$r+0.5*R$r" ($q.peMean3Y + $q.peStd3Y * 0.5) (Red $sheet2 "T$r")
    Set-CellFormula $sheet2 "U$r" "Q$r-R$r" ($q.peMean3Y - $q.peStd3Y) (Red $sheet2 "U$r")
    Set-CellFormula $sheet2 "V$r" "Q$r-0.5*R$r" ($q.peMean3Y - $q.peStd3Y * 0.5) (Red $sheet2 "V$r")
    Set-CellFormula $sheet2 "W$r" "PERCENTRANK(`$P`$2:`$P`$14,P$r)" $q.pePercentile3Y (Red $sheet2 "W$r")
    if ($null -ne $q.psTtmQuarter) {
      Set-CellFormula $sheet2 "X$r" "E$r/SUM(F${r}:F${r3})" $q.psTtmQuarter (Red $sheet2 "X$r")
    }
    Set-CellFormula $sheet2 "Y$r" "AVERAGEIFS(`$X`$2:`$X`$14,`$A`$2:`$A`$14,"">=""&EDATE(A$r,-37))" $q.psMean3Y (Red $sheet2 "Y$r")
    Set-CellFormula $sheet2 "Z$r" "_xlfn.STDEV.P(`$X`$2:`$X`$14)" $q.psStd3Y (Red $sheet2 "Z$r")
    Set-CellFormula $sheet2 "AA$r" "Y$r+Z$r" ($q.psMean3Y + $q.psStd3Y) (Red $sheet2 "AA$r")
    Set-CellFormula $sheet2 "AB$r" "Y$r+0.5*Z$r" ($q.psMean3Y + $q.psStd3Y * 0.5) (Red $sheet2 "AB$r")
    Set-CellFormula $sheet2 "AC$r" "Y$r-Z$r" ($q.psMean3Y - $q.psStd3Y) (Red $sheet2 "AC$r")
    Set-CellFormula $sheet2 "AD$r" "Y$r-0.5*Z$r" ($q.psMean3Y - $q.psStd3Y * 0.5) (Red $sheet2 "AD$r")
    Set-CellFormula $sheet2 "AE$r" "PERCENTRANK(`$X`$2:`$X`$14,X$r)" $q.psPercentile3Y (Red $sheet2 "AE$r")
  }

  $f = $dataObj.forecast
  $pe = $dataObj.valuationMultiples.pe
  $ps = $dataObj.valuationMultiples.ps
  $currentClose = [double]$dataObj.currentClose
  $shares = [double]$dataObj.currentShares
  $marketCap = [double]$dataObj.currentMarketCap
  $profitTtmQ1 = [double]$f.profitTtmQ1
  $revenueTtmQ1 = [double]$f.revenueTtmQ1
  $profitTtmQ2 = [double]$f.profitTtmQ2Expected
  $revenueTtmQ2 = [double]$f.revenueTtmQ2Expected
  $forecastRevenueGrowth = ([double]$f.revenue2026 / 172.139153 - 1) * 100
  $annualRevenue2025 = 0.0
  $annualProfit2025 = 0.0
  foreach ($qr in $dataObj.quarterRows) {
    if ([string]$qr.reportDate -like "2025-*") {
      $annualRevenue2025 += [double]$qr.revenue
      $annualProfit2025 += [double]$qr.parentProfit
    }
  }
  $forecastRevenueGrowth = ([double]$f.revenue2026 / $annualRevenue2025 - 1) * 100
  $forecastProfitGrowth = ([double]$f.netProfit2026 / $annualProfit2025 - 1) * 100

  Set-CellText $sheet4 "A1" "$CompanyName - 估值目标价分析（Q2 2026）" (Red $sheet4 "A1")
  Set-CellText $sheet4 "A2" "当前总市值（亿元）" (Red $sheet4 "A2")
  Set-CellNumber $sheet4 "B2" $marketCap (Red $sheet4 "B2")
  Set-CellText $sheet4 "A3" "Q1 2026 近一年营收（亿元）" (Red $sheet4 "A3")
  Set-CellFormula $sheet4 "B3" "SUM(季度财报!F2:F5)" $revenueTtmQ1 (Red $sheet4 "B3")
  Set-CellFormula $sheet4 "B4" "B2/B3" ($marketCap / $revenueTtmQ1) (Red $sheet4 "B4")
  Set-CellText $sheet4 "A5" "总股本（亿股）" (Red $sheet4 "A5")
  Set-CellNumber $sheet4 "B5" $shares (Red $sheet4 "B5")
  Set-CellNumber $sheet4 "B6" $f.expectedRevenueQ2 (Red $sheet4 "B6")
  Set-CellNumber $sheet4 "D6" $f.expectedProfitQ2 (Red $sheet4 "D6")
  Set-CellText $sheet4 "F6" "待定" (Red $sheet4 "F6")
  Set-CellText $sheet4 "H6" "待定" (Red $sheet4 "H6")
  Set-CellFormula $sheet4 "B7" "SUM(季度财报!F2:F4)+B6" $revenueTtmQ2 (Red $sheet4 "B7")
  Set-CellFormula $sheet4 "D7" "SUM(季度财报!G2:G4)+D6" $profitTtmQ2 (Red $sheet4 "D7")
  Set-CellFormula $sheet4 "B8" "B7/B3-1" (($revenueTtmQ2 / $revenueTtmQ1) - 1) (Red $sheet4 "B8")
  Set-CellFormula $sheet4 "B9" "SUM(季度财报!G2:G5)" $profitTtmQ1 (Red $sheet4 "B9")
  Set-CellText $sheet4 "C9" "Q1 2026 单季净利润（亿元）" (Red $sheet4 "C9")
  Set-CellFormula $sheet4 "D9" "季度财报!G2" ([double]$dataObj.quarterRows[0].parentProfit) (Red $sheet4 "D9")
  Set-CellText $sheet4 "A10" "Q2预期净利润较Q1增长率" (Red $sheet4 "A10")
  Set-CellFormula $sheet4 "B10" "D7/B9-1" (($profitTtmQ2 / $profitTtmQ1) - 1) (Red $sheet4 "B10")

  $monthlyPe = $dataObj.valuationMultiples.monthly.pe
  $monthlyPs = $dataObj.valuationMultiples.monthly.ps
  $quarterPe = $dataObj.valuationMultiples.quarterly.pe
  $quarterPs = $dataObj.valuationMultiples.quarterly.ps
  $q1ToQ3Profit = $profitTtmQ2 - [double]$f.expectedProfitQ2
  $q1ToQ3Revenue = $revenueTtmQ2 - [double]$f.expectedRevenueQ2

  function Set-PeSensitivity($r, $mult, $targetPrice) {
    $changedProfitPrice = (($q1ToQ3Profit + [double]$f.expectedProfitQ2 * 1.01) * $mult / $shares)
    $changedValue = $changedProfitPrice - $targetPrice
    Set-CellFormula $sheet4 "F$r" "D$r" $targetPrice (Red $sheet4 "F$r")
    Set-CellFormula $sheet4 "G$r" "(SUM(季度财报!`$G`$2:`$G`$4)+`$D`$6*1.01)*B$r/`$B`$5-F$r" $changedValue (Red $sheet4 "G$r")
    Set-CellFormula $sheet4 "H$r" "G$r/F$r" ($changedValue / $targetPrice) (Red $sheet4 "H$r")
  }

  function Set-PsSensitivity($r, $mult, $targetPrice) {
    $changedRevenuePrice = (($q1ToQ3Revenue + [double]$f.expectedRevenueQ2 * 1.01) * $mult / $shares)
    $changedValue = $changedRevenuePrice - $targetPrice
    Set-CellFormula $sheet4 "F$r" "D$r" $targetPrice (Red $sheet4 "F$r")
    Set-CellFormula $sheet4 "G$r" "(SUM(季度财报!`$F`$2:`$F`$4)+`$B`$6*1.01)*B$r/`$B`$5-F$r" $changedValue (Red $sheet4 "G$r")
    Set-CellFormula $sheet4 "H$r" "G$r/F$r" ($changedValue / $targetPrice) (Red $sheet4 "H$r")
  }

  function Set-TargetHeader($r, $kind) {
    Set-CellText $sheet4 "A$r" "$kind情景" (Red $sheet4 "A$r")
    Set-CellText $sheet4 "B$r" "$kind倍数" (Red $sheet4 "B$r")
    Set-CellText $sheet4 "C$r" "目标市值（亿元）" (Red $sheet4 "C$r")
    Set-CellText $sheet4 "D$r" "目标股价（元）" (Red $sheet4 "D$r")
    Set-CellText $sheet4 "E$r" "较当前涨跌幅" (Red $sheet4 "E$r")
    if ($kind -eq "PE") {
      Set-CellText $sheet4 "F$r" "净利润符合预期股价" (Red $sheet4 "F$r")
      Set-CellText $sheet4 "G$r" "净利润±1%，股价变动值" (Red $sheet4 "G$r")
      Set-CellText $sheet4 "H$r" "净利润增长1%，股价变动比率" (Red $sheet4 "H$r")
    } else {
      Set-CellText $sheet4 "F$r" "营收符合预期" (Red $sheet4 "F$r")
      Set-CellText $sheet4 "G$r" "营收±1%，股价变动值" (Red $sheet4 "G$r")
      Set-CellText $sheet4 "H$r" "营收增长1%，股价变动比率" (Red $sheet4 "H$r")
    }
  }

  function Write-PeRows($rows) {
    foreach ($row in $rows) {
      $r = $row.r
      $targetCap = $row.mult * $profitTtmQ2
      $targetPrice = $targetCap / $shares
      Set-CellText $sheet4 "A$r" $row.label (Red $sheet4 "A$r")
      Set-CellFormula $sheet4 "B$r" $row.formula $row.mult (Red $sheet4 "B$r")
      Set-CellFormula $sheet4 "C$r" "B$r*`$D`$7" $targetCap (Red $sheet4 "C$r")
      Set-CellFormula $sheet4 "D$r" "C$r/`$B`$5" $targetPrice (Red $sheet4 "D$r")
      Set-CellFormula $sheet4 "E$r" "(D$r-月度数据!`$C`$2)/月度数据!`$C`$2" (($targetPrice - $currentClose) / $currentClose) (Red $sheet4 "E$r")
      Set-PeSensitivity $r $row.mult $targetPrice
    }
  }

  function Write-PsRows($rows) {
    foreach ($row in $rows) {
      $r = $row.r
      $targetCap = $row.mult * $revenueTtmQ2
      $targetPrice = $targetCap / $shares
      Set-CellText $sheet4 "A$r" $row.label (Red $sheet4 "A$r")
      Set-CellFormula $sheet4 "B$r" $row.formula $row.mult (Red $sheet4 "B$r")
      Set-CellFormula $sheet4 "C$r" "B$r*`$B`$7" $targetCap (Red $sheet4 "C$r")
      Set-CellFormula $sheet4 "D$r" "C$r/`$B`$5" $targetPrice (Red $sheet4 "D$r")
      Set-CellFormula $sheet4 "E$r" "(D$r-月度数据!`$C`$2)/月度数据!`$C`$2" (($targetPrice - $currentClose) / $currentClose) (Red $sheet4 "E$r")
      Set-PsSensitivity $r $row.mult $targetPrice
    }
  }

  Set-CellText $sheet4 "A12" "月度数据目标价测算（近3年月度PE/PS）" (Red $sheet4 "A12")
  Set-TargetHeader 13 "PE"
  Write-PeRows @(
    @{ r=14; label="月度PE低值（-1σ）"; formula="月度数据!`$V`$2"; mult=([double]$monthlyPe.low) },
    @{ r=15; label="月度PE低值（-0.5σ）"; formula="月度数据!`$W`$2"; mult=([double]$monthlyPe.low05) },
    @{ r=16; label="月度PE均值"; formula="月度数据!`$R`$2"; mult=([double]$monthlyPe.mean) },
    @{ r=17; label="月度PE高值（+0.5σ）"; formula="月度数据!`$U`$2"; mult=([double]$monthlyPe.high05) },
    @{ r=18; label="月度PE高值（+1σ）"; formula="月度数据!`$T`$2"; mult=([double]$monthlyPe.high) },
    @{ r=19; label="月度PE 2倍低值"; formula="B14*2"; mult=([double]$monthlyPe.low * 2) }
  )

  Set-TargetHeader 21 "PS"
  Write-PsRows @(
    @{ r=22; label="月度PS低值（-1σ）"; formula="月度数据!`$AD`$2"; mult=([double]$monthlyPs.low) },
    @{ r=23; label="月度PS低值（-0.5σ）"; formula="月度数据!`$AE`$2"; mult=([double]$monthlyPs.low05) },
    @{ r=24; label="月度PS均值"; formula="月度数据!`$Z`$2"; mult=([double]$monthlyPs.mean) },
    @{ r=25; label="月度PS高值（+0.5σ）"; formula="月度数据!`$AC`$2"; mult=([double]$monthlyPs.high05) },
    @{ r=26; label="月度PS高值（+1σ）"; formula="月度数据!`$AB`$2"; mult=([double]$monthlyPs.high) },
    @{ r=27; label="月度PS 2倍低值"; formula="B22*2"; mult=([double]$monthlyPs.low * 2) }
  )

  Set-CellText $sheet4 "A29" "季度数据目标价测算（近3年月度PE/PS）" (Red $sheet4 "A29")
  Set-TargetHeader 30 "PE"
  Write-PeRows @(
    @{ r=31; label="季度PE低值（-1σ）"; formula="季度财报!`$U`$2"; mult=([double]$quarterPe.low) },
    @{ r=32; label="季度PE低值（-0.5σ）"; formula="季度财报!`$V`$2"; mult=([double]$quarterPe.low05) },
    @{ r=33; label="季度PE均值"; formula="季度财报!`$Q`$2"; mult=([double]$quarterPe.mean) },
    @{ r=34; label="季度PE高值（+0.5σ）"; formula="季度财报!`$T`$2"; mult=([double]$quarterPe.high05) },
    @{ r=35; label="季度PE高值（+1σ）"; formula="季度财报!`$S`$2"; mult=([double]$quarterPe.high) },
    @{ r=36; label="季度PE 2倍低值"; formula="B31*2"; mult=([double]$quarterPe.low * 2) }
  )

  Set-TargetHeader 38 "PS"
  Write-PsRows @(
    @{ r=39; label="季度PS低值（-1σ）"; formula="季度财报!`$AC`$2"; mult=([double]$quarterPs.low) },
    @{ r=40; label="季度PS低值（-0.5σ）"; formula="季度财报!`$AD`$2"; mult=([double]$quarterPs.low05) },
    @{ r=41; label="季度PS均值"; formula="季度财报!`$Y`$2"; mult=([double]$quarterPs.mean) },
    @{ r=42; label="季度PS高值（+0.5σ）"; formula="季度财报!`$AB`$2"; mult=([double]$quarterPs.high05) },
    @{ r=43; label="季度PS高值（+1σ）"; formula="季度财报!`$AA`$2"; mult=([double]$quarterPs.high) },
    @{ r=44; label="季度PS 2倍低值"; formula="B39*2"; mult=([double]$quarterPs.low * 2) }
  )

  $currentPe = $marketCap / $profitTtmQ1

  $peLowTarget = ([double]$monthlyPe.low * $profitTtmQ2) / $shares
  $peMeanTarget = ([double]$monthlyPe.mean * $profitTtmQ2) / $shares
  $peHighTarget = ([double]$monthlyPe.high * $profitTtmQ2) / $shares
  $psLowTarget = ([double]$monthlyPs.low * $revenueTtmQ2) / $shares
  $psMeanTarget = ([double]$monthlyPs.mean * $revenueTtmQ2) / $shares
  $psHighTarget = ([double]$monthlyPs.high * $revenueTtmQ2) / $shares
  $currentPs = $marketCap / $revenueTtmQ1
  $conclusion = if ($currentClose -lt $psMeanTarget) { "偏低到合理区间" } elseif ($currentClose -lt $psHighTarget) { "合理偏高" } else { "偏高" }
  $buy = if ($currentClose -lt $psMeanTarget) { "可小仓位关注" } elseif ($currentClose -lt $psHighTarget) { "不建议追高，等回调" } else { "不值得买入" }

  $forecastRevenueGrowthPct = [double]$f.forecastRevenueGrowth * 100
  $forecastProfitGrowthPct = [double]$f.forecastProfitGrowth * 100
  $forecastDeductGrowthPct = [double]$f.forecastDeductBaseProfitGrowth * 100
  $pegProfit = if ($forecastProfitGrowthPct -gt 0) { $currentPe / $forecastProfitGrowthPct } else { $null }
  $pegDeduct = if ($forecastDeductGrowthPct -gt 0) { $currentPe / $forecastDeductGrowthPct } else { $null }
  $requiredGrowthPct = $currentPe
  function FmtMaybe($value, $format) {
    if ($null -eq $value) { return "不可用" }
    $d = [double]$value
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return "不可用" }
    return $d.ToString($format, $culture)
  }

  Set-CellText $sheet4 "B45" ("月度PS均值{0:N2}x目标价约{1:N2}元；季度PS均值{2:N2}x目标价约{3:N2}元。Q2预期营收{4:N2}亿元、归母净利润{5:N2}亿元。" -f [double]$monthlyPs.mean, $psMeanTarget, [double]$quarterPs.mean, (([double]$quarterPs.mean * $revenueTtmQ2) / $shares), [double]$f.expectedRevenueQ2, [double]$f.expectedProfitQ2) (Red $sheet4 "B45")
  Set-CellText $sheet4 "B46" ("结论：以{0:yyyy-MM-dd}收盘价{1:N2}元计，估值判断为{2}；操作上{3}。" -f ([datetime]$dataObj.closeDate), $currentClose, $conclusion, $buy) (Red $sheet4 "B46")

  Set-CellText $sheet4 "A47" "数据来源" (Red $sheet4 "A47")
  Set-CellText $sheet4 "B47" ("Q2预期营收：同花顺F10详细指标预测，2026年营收平均{0:N2}亿元；扣除2026Q1实际{1:N3}亿元后，按2025年Q2在Q2-Q4收入占比{2:P2}分配，得到{3:N2}亿元。" -f [double]$f.revenue2026, [double]$dataObj.quarterRows[0].revenue, [double]$f.revenueQ2Share2025, [double]$f.expectedRevenueQ2) (Red $sheet4 "B47")
  Set-CellText $sheet4 "B48" ("Q2预期净利润：同花顺F10盈利预测，截至{0}，预测2026年归母净利润{1:N2}亿元；扣除2026Q1实际{2:N3}亿元后，按2025年Q2在Q2-Q4归母净利润占比{3:P2}分配，得到{4:N2}亿元。" -f [string]$f.sourceDate, [double]$f.netProfit2026, [double]$dataObj.quarterRows[0].parentProfit, [double]$f.profitQ2Share2025, [double]$f.expectedProfitQ2) (Red $sheet4 "B48")
  Set-CellText $sheet4 "B49" "历史行情：东方财富历史K线接口，fqt=0，不复权收盘价；股本：同花顺F10股本结构/历次股本变动。PE/PS TTM按总股本口径总市值计算。" (Red $sheet4 "B49")
  Set-CellText $sheet4 "B50" "财报数据：东方财富F10主要指标、利润表、资产负债表；月度F-O按披露后所属季度填入。Q/Y列按披露日取当时已公开的最近4个单季财报。行业与公司表述参考公司2025年年报、2026年一季报及公开研报。" (Red $sheet4 "B50")

  $industryText = if ($CompanyName -eq "润泽科技") { "行业情况：公司处于IDC/AIDC算力基础设施链条，AI算力需求和东数西算带来需求支撑；但行业重资产、用电指标、上架率和客户集中度会放大周期波动。" } else { "行业情况：需结合公司所处行业景气度、订单/产能周期、竞争格局和资本开支强度判断，不能只看估值倍数。" }
  $riskText = if ($CompanyName -eq "润泽科技") { "风险因素：2025年归母净利润受非经常因素影响较大，直接用归母同比会压低2026年机构预测增速；同时AIDC扩张需要持续资本开支，若上架率或大客户需求低于预期，PS估值会先承压。" } else { "风险因素：若预测利润无法兑现、毛利率下滑、应收或存货周转恶化，当前目标价应下修；高估值公司尤其不能只看乐观情景。" }
  $positiveText = if ($CompanyName -eq "润泽科技") { "正面信号：2026Q1营收和归母净利润继续增长，经营现金流较强；AIDC收入占比提升，若机构预测营收增速兑现，成长性可以支撑部分估值溢价。" } else { "正面信号：若营收、利润、现金流同步改善，且机构预测增速高于PEG≤1所需增速，则估值容忍度可提高。" }

  Set-CellText $sheet4 "A51" "结论分析" (Red $sheet4 "A51")
  Set-CellText $sheet4 "A52" "PE法分析" (Red $sheet4 "A52")
  Set-CellText $sheet4 "B52" ("PE法：当前PE TTM约{0:N1}x，月度PE低1σ/均值/高1σ目标价约{1:N2}/{2:N2}/{3:N2}元；按PE看，当前价格相对均值情景{4}。" -f $currentPe, $peLowTarget, $peMeanTarget, $peHighTarget, $(if ($currentClose -lt $peMeanTarget) { "仍有空间" } else { "已经偏高" })) (Red $sheet4 "B52")
  Set-CellText $sheet4 "A53" "PS法分析" (Red $sheet4 "A53")
  Set-CellText $sheet4 "B53" ("PS法：当前PS TTM约{0:N2}x，月度PS低1σ/均值/高1σ目标价约{1:N2}/{2:N2}/{3:N2}元；按PS看，当前价格相对均值情景{4}。" -f $currentPs, $psLowTarget, $psMeanTarget, $psHighTarget, $(if ($currentClose -lt $psMeanTarget) { "不高" } else { "偏高" })) (Red $sheet4 "B53")
  Set-CellText $sheet4 "A54" "PEG分析" (Red $sheet4 "A54")
  Set-CellText $sheet4 "B54" ("PEG：机构预测2026营收增速约{0}%，归母净利润增速约{1}%；PEG≤1要求净利润增速≥{2:N1}%。若用营收增速硬套，要求营收增速也≥{2:N1}%，但这不是标准PEG。按扣非基数估算利润增速约{3}%，PEG约{4}。" -f (FmtMaybe $forecastRevenueGrowthPct "N1"), (FmtMaybe $forecastProfitGrowthPct "N1"), $requiredGrowthPct, (FmtMaybe $forecastDeductGrowthPct "N1"), (FmtMaybe $pegDeduct "N2")) (Red $sheet4 "B54")
  Set-CellText $sheet4 "A55" "行业情况" (Red $sheet4 "A55")
  Set-CellText $sheet4 "B55" $industryText (Red $sheet4 "B55")
  Set-CellText $sheet4 "A56" "风险因素" (Red $sheet4 "A56")
  Set-CellText $sheet4 "B56" $riskText (Red $sheet4 "B56")
  Set-CellText $sheet4 "A57" "正面信号" (Red $sheet4 "A57")
  Set-CellText $sheet4 "B57" $positiveText (Red $sheet4 "B57")

  Set-Dimension $sheet1 "A1:AF$($dataObj.monthlyRows.Count + 1)"
  Set-Dimension $sheet4 "A1:H57"

  function Remove-WorkbookSheetByName($sheetName) {
    [xml]$workbookDoc = Read-ZipEntry $zip "xl/workbook.xml"
    $wbNs = [System.Xml.XmlNamespaceManager]::new($workbookDoc.NameTable)
    $wbNs.AddNamespace("x", $ns)
    $sheetNode = $workbookDoc.SelectSingleNode("//x:sheet[@name='$sheetName']", $wbNs)
    if ($null -eq $sheetNode) { return }
    $rid = $sheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    [void]$sheetNode.ParentNode.RemoveChild($sheetNode)

    [xml]$relsDoc = Read-ZipEntry $zip "xl/_rels/workbook.xml.rels"
    $relsNs = [System.Xml.XmlNamespaceManager]::new($relsDoc.NameTable)
    $relsNs.AddNamespace("r", "http://schemas.openxmlformats.org/package/2006/relationships")
    $relNode = $relsDoc.SelectSingleNode("//r:Relationship[@Id='$rid']", $relsNs)
    $partName = $null
    if ($relNode) {
      $targetName = $relNode.GetAttribute("Target")
      if ($targetName.StartsWith("/")) {
        $partName = $targetName.TrimStart("/")
      } else {
        $partName = "xl/" + $targetName
      }
      [void]$relNode.ParentNode.RemoveChild($relNode)
    }

    if ($partName) {
      $entry = $zip.GetEntry($partName)
      if ($entry) { $entry.Delete() }
      [xml]$typesDoc = Read-ZipEntry $zip "[Content_Types].xml"
      $typesNs = [System.Xml.XmlNamespaceManager]::new($typesDoc.NameTable)
      $typesNs.AddNamespace("ct", "http://schemas.openxmlformats.org/package/2006/content-types")
      $overrideNode = $typesDoc.SelectSingleNode("//ct:Override[@PartName='/$partName']", $typesNs)
      if ($overrideNode) { [void]$overrideNode.ParentNode.RemoveChild($overrideNode) }
      Write-ZipEntry $zip "[Content_Types].xml" $typesDoc.OuterXml
    }

    Write-ZipEntry $zip "xl/workbook.xml" $workbookDoc.OuterXml
    Write-ZipEntry $zip "xl/_rels/workbook.xml.rels" $relsDoc.OuterXml
  }

  Remove-WorkbookSheetByName "Sheet1"

  Write-ZipEntry $zip "xl/styles.xml" $styles.OuterXml
  Write-ZipEntry $zip $sheet1Path $sheet1.OuterXml
  Write-ZipEntry $zip $sheet2Path $sheet2.OuterXml
  Write-ZipEntry $zip $sheet4Path $sheet4.OuterXml
}
finally {
  $zip.Dispose()
}

Write-Host "Wrote $Target"
