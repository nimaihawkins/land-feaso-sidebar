param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v37.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v38.xlsx",
  [string]$BrandHeaderPath = "c:\Projects\land-feaso-sidebar\brand\xfeaso-header.png"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Drawing

$NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

$CT_WORKSHEET_ORDER = @(
  "sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData",
  "sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter",
  "sortState","dataConsolidate","customSheetViews","mergeCells","phoneticPr",
  "conditionalFormatting","dataValidations","hyperlinks","printOptions",
  "pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks",
  "customProperties","cellWatches","ignoredErrors","smartTags","drawing",
  "legacyDrawing","legacyDrawingHF","drawingHF","picture","oleObjects",
  "controls","webPublishItems","tableParts","extLst"
)
$ORDER_INDEX = @{}
for ($i = 0; $i -lt $CT_WORKSHEET_ORDER.Count; $i++) { $ORDER_INDEX[$CT_WORKSHEET_ORDER[$i]] = $i }

function Sort-WorksheetChildren([xml]$doc) {
  $ws = $doc.DocumentElement
  $nodes = @($ws.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
  $sorted = $nodes | Sort-Object {
    if ($ORDER_INDEX.ContainsKey($_.LocalName)) { $ORDER_INDEX[$_.LocalName] } else { 999 }
  }
  foreach ($n in $sorted) { [void]$ws.AppendChild($n) }
}

function Load-XmlFromZip($zip, [string]$path) {
  $e = $zip.GetEntry($path)
  if ($null -eq $e) { throw "Missing zip entry: $path" }
  $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
  $txt = $sr.ReadToEnd(); $sr.Close()
  $doc = New-Object System.Xml.XmlDocument
  $doc.PreserveWhitespace = $true
  $doc.LoadXml($txt)
  return $doc
}

function Get-XmlBytes([xml]$doc) {
  $ms = New-Object System.IO.MemoryStream
  $settings = New-Object System.Xml.XmlWriterSettings
  $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
  $settings.Indent = $false
  $settings.OmitXmlDeclaration = $false
  $w = [System.Xml.XmlWriter]::Create($ms, $settings)
  $doc.Save($w)
  $w.Flush(); $w.Close()
  return $ms.ToArray()
}

function Get-Row([xml]$doc, [int]$rn) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  return $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
}

function Ensure-Cell([xml]$doc, [int]$rn, [string]$colL, [string]$defaultStyle = "") {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $row = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
  if ($null -eq $row) {
    $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
    $row = $doc.CreateElement("row", $NS_M)
    $row.SetAttribute("r", [string]$rn)
    [void]$sd.AppendChild($row)
  }
  $addr = "$colL$rn"
  $c = $row.SelectSingleNode("m:c[@r='$addr']", $nsm)
  if ($null -eq $c) {
    $c = $doc.CreateElement("c", $NS_M)
    $c.SetAttribute("r", $addr)
    if ($defaultStyle -ne "") { $c.SetAttribute("s", $defaultStyle) }
    # Insert in approximate column order
    $targetIdx = 0
    foreach ($ch in $colL.ToCharArray()) { $targetIdx = $targetIdx * 26 + ([int]$ch - 64) }
    $inserted = $false
    foreach ($ex in @($row.SelectNodes("m:c", $nsm))) {
      $er = $ex.GetAttribute("r") -replace '\d+', ''
      $eIdx = 0
      foreach ($ch in $er.ToCharArray()) { $eIdx = $eIdx * 26 + ([int]$ch - 64) }
      if ($eIdx -gt $targetIdx) {
        [void]$row.InsertBefore($c, $ex)
        $inserted = $true
        break
      }
    }
    if (-not $inserted) { [void]$row.AppendChild($c) }
  }
  return $c
}

function Get-Cell([xml]$doc, [string]$addr) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  return $doc.SelectSingleNode("//m:sheetData/m:row/m:c[@r='$addr']", $nsm)
}

function Set-CellInlineKeepStyle([xml]$doc, [string]$addr, [string]$text) {
  $rn = [int]($addr -replace '[A-Z]+', '')
  $colL = $addr -replace '\d+', ''
  $c = Ensure-Cell $doc $rn $colL
  $sAttr = $c.GetAttribute("s")
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.SetAttribute("r", $addr)
  if ($sAttr) { $c.SetAttribute("s", $sAttr) }
  $c.SetAttribute("t", "inlineStr")
  $isEl = $doc.CreateElement("is", $NS_M)
  $tEl = $doc.CreateElement("t", $NS_M)
  $tEl.InnerText = $text
  [void]$isEl.AppendChild($tEl)
  [void]$c.AppendChild($isEl)
}

function Set-CellFormulaKeepStyle([xml]$doc, [string]$addr, [string]$formula, [string]$tAttr = "str") {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { return }
  $sAttr = $c.GetAttribute("s")
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $c.SetAttribute("r", $addr)
  if ($sAttr) { $c.SetAttribute("s", $sAttr) }
  if ($tAttr) { $c.SetAttribute("t", $tAttr) }
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
}

function Clear-Cell([xml]$doc, [string]$addr, [string]$newStyle = "") {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { return }
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  if ($newStyle -ne "") { $c.SetAttribute("s", $newStyle) }
}

function Build-NeutralXfeasoLogoPng([string]$srcPngPath, [int]$targetW = 404, [int]$targetH = 86) {
  $src = [System.Drawing.Image]::FromFile($srcPngPath)
  $bmp = New-Object System.Drawing.Bitmap($targetW, $targetH, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  try {
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $scale = [math]::Min([double]$targetW / $src.Width, [double]$targetH / $src.Height)
    $drawW = [int][math]::Round($src.Width * $scale)
    $drawH = [int][math]::Round($src.Height * $scale)
    $yOff = [int][math]::Round(($targetH - $drawH) / 2.0)
    $g.DrawImage($src, 0, $yOff, $drawW, $drawH)
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    return $ms.ToArray()
  } finally {
    $g.Dispose()
    $bmp.Dispose()
    $src.Dispose()
  }
}

function Set-PrintFooter([xml]$doc, [string]$leftText, [string]$rightText) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $hf = $doc.SelectSingleNode("//m:worksheet/m:headerFooter", $nsm)
  if ($null -eq $hf) {
    $hf = $doc.CreateElement("headerFooter", $NS_M)
    [void]$doc.DocumentElement.AppendChild($hf)
  }
  $oldF = $hf.SelectSingleNode("m:oddFooter", $nsm)
  if ($null -eq $oldF) {
    $oldF = $doc.CreateElement("oddFooter", $NS_M)
    [void]$hf.AppendChild($oldF)
  }
  $oldF.InnerText = "&L$leftText&R$rightText"
}

function Add-IgnoredError([xml]$doc, [string]$sqref, [bool]$numAsText = $true, [bool]$formulaErr = $false) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $ieRoot = $doc.SelectSingleNode("//m:worksheet/m:ignoredErrors", $nsm)
  if ($null -eq $ieRoot) {
    $ieRoot = $doc.CreateElement("ignoredErrors", $NS_M)
    [void]$doc.DocumentElement.AppendChild($ieRoot)
  }
  $ie = $doc.CreateElement("ignoredError", $NS_M)
  $ie.SetAttribute("sqref", $sqref)
  if ($numAsText) { $ie.SetAttribute("numberStoredAsText", "1") }
  if ($formulaErr) { $ie.SetAttribute("formula", "1") }
  [void]$ieRoot.AppendChild($ie)
}

function Add-MintSwatchStyle([xml]$stDoc, [int]$baseStyleIdx) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $fillsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:fills", $nsm)
  $fontsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:fonts", $nsm)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)

  # Mint fill #DDF3E4
  $fEl = $stDoc.CreateElement("fill", $NS_M)
  $pf = $stDoc.CreateElement("patternFill", $NS_M)
  $pf.SetAttribute("patternType", "solid")
  $fg = $stDoc.CreateElement("fgColor", $NS_M)
  $fg.SetAttribute("rgb", "FFDDF3E4")
  $bg = $stDoc.CreateElement("bgColor", $NS_M)
  $bg.SetAttribute("indexed", "64")
  [void]$pf.AppendChild($fg)
  [void]$pf.AppendChild($bg)
  [void]$fEl.AppendChild($pf)
  [void]$fillsEl.AppendChild($fEl)
  $newFillId = $fillsEl.SelectNodes("m:fill", $nsm).Count - 1
  $fillsEl.SetAttribute("count", [string]($newFillId + 1))

  # Clone font with forest green #14532D bold
  $baseXf = $xfsEl.SelectNodes("m:xf", $nsm)[$baseStyleIdx]
  $baseFontId = [int]$baseXf.GetAttribute("fontId")
  $fnClone = $fontsEl.SelectNodes("m:font", $nsm)[$baseFontId].CloneNode($true)
  $col = $fnClone.SelectSingleNode("m:color", $nsm)
  if ($null -eq $col) { $col = $stDoc.CreateElement("color", $NS_M); [void]$fnClone.AppendChild($col) }
  $col.RemoveAttribute("theme"); $col.RemoveAttribute("indexed"); $col.RemoveAttribute("tint")
  $col.SetAttribute("rgb", "FF14532D")
  if ($null -eq $fnClone.SelectSingleNode("m:b", $nsm)) {
    [void]$fnClone.InsertBefore($stDoc.CreateElement("b", $NS_M), $fnClone.FirstChild)
  }
  [void]$fontsEl.AppendChild($fnClone)
  $newFontId = $fontsEl.SelectNodes("m:font", $nsm).Count - 1
  $fontsEl.SetAttribute("count", [string]($newFontId + 1))

  # Clone xf
  $xfClone = $baseXf.CloneNode($true)
  $xfClone.SetAttribute("fillId", [string]$newFillId)
  $xfClone.SetAttribute("fontId", [string]$newFontId)
  $xfClone.SetAttribute("applyFill", "1")
  $xfClone.SetAttribute("applyFont", "1")
  [void]$xfsEl.AppendChild($xfClone)
  $newXfId = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($newXfId + 1))
  return $newXfId
}

Write-Output "Reading $InPath (FileShare.ReadWrite)..."
$inFs = New-Object System.IO.FileStream($InPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$srcZip = New-Object System.IO.Compression.ZipArchive($inFs, [System.IO.Compression.ZipArchiveMode]::Read)

$wbDoc = Load-XmlFromZip $srcZip "xl/workbook.xml"
$relsDoc = Load-XmlFromZip $srcZip "xl/_rels/workbook.xml.rels"
$stDoc = Load-XmlFromZip $srcZip "xl/styles.xml"

$rmap = @{}
foreach ($rel in $relsDoc.Relationships.Relationship) { $rmap[$rel.Id] = "xl/" + $rel.Target.TrimStart("/") }

$wbNsm = New-Object System.Xml.XmlNamespaceManager($wbDoc.NameTable)
$wbNsm.AddNamespace("m", $NS_M)
$wbNsm.AddNamespace("r", $NS_R)
$sheetPath = @{}
foreach ($s in $wbDoc.SelectNodes("//m:sheets/m:sheet", $wbNsm)) {
  $sheetPath[$s.GetAttribute("name")] = $rmap[$s.GetAttribute("id", $NS_R)]
}

$patchedParts = @{}

# 1. Replace Oreana logo (xl/media/image1.png) with neutral xFEASO mark
$logoBytes = Build-NeutralXfeasoLogoPng $BrandHeaderPath 404 86
$patchedParts["xl/media/image1.png"] = $logoBytes
Write-Output "Replaced xl/media/image1.png with neutral xFEASO mark ($($logoBytes.Length) bytes)"

# 2. Institutional Monochrome + Excel-Green palette for Loans fills (fillId 42..61) + unify Calibri -> Arial
$stNsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
$stNsm.AddNamespace("m", $NS_M)
$fillsNodes = $stDoc.SelectNodes("//m:styleSheet/m:fills/m:fill", $stNsm)
$loanPalette = @(
  "FF1F1F1F", # Loan 1 - Land (Charcoal)
  "FF107C41", # Loan 2 - Excel Green
  "FF334155", # Loan 3 - Slate 700
  "FF1B5E3A", # Loan 4 - Deep Forest
  "FF475569", # Loan 5 - Slate 600
  "FF2D6A4F", # Loan 6 - Pine Green
  "FF3F3F46", # Loan 7 - Zinc 700
  "FF1E6B47", # Loan 8 - Emerald Dark
  "FF52525B", # Loan 9 - Zinc 600
  "FF0F766E", # Loan 10 - Teal 700
  "FF374151", # Loan 11 - Gray 700
  "FF262626", # Loan 12 - Neutral 800
  "FF166534", # Loan 13 - Green 800
  "FF4B5563", # Loan 14 - Gray 600
  "FF1E4D3B", # Loan 15 - Forest Dark
  "FF57534E", # Loan 16 - Stone 600
  "FF115E59", # Loan 17 - Teal 800
  "FF334155", # Loan 18 - Slate 700
  "FF3F6212", # Loan 19 - Olive Dark
  "FF44403C"  # Loan 20 - Stone 700
)
for ($i = 0; $i -lt 20; $i++) {
  $fIdx = 42 + $i
  if ($fIdx -lt $fillsNodes.Count) {
    $fg = $fillsNodes[$fIdx].SelectSingleNode("m:patternFill/m:fgColor", $stNsm)
    if ($null -ne $fg) { $fg.SetAttribute("rgb", $loanPalette[$i]) }
  }
}
$fontNodes = $stDoc.SelectNodes("//m:styleSheet/m:fonts/m:font", $stNsm)
foreach ($fi in @(29, 30, 31, 34, 35, 37, 89, 90)) {
  if ($fi -lt $fontNodes.Count) {
    $nmEl = $fontNodes[$fi].SelectSingleNode("m:name", $stNsm)
    if ($null -ne $nmEl -and $nmEl.GetAttribute("val") -eq "Calibri") {
      $nmEl.SetAttribute("val", "Arial")
    }
  }
}
Write-Output "Updated Loans institutional palette (fillId 42..61) + unified Calibri -> Arial"

# 3. SENSITIVITY: globally unique CF priorities so blank guard suppresses pink wash in BOTH Sec 1 & Sec 2
$d = Load-XmlFromZip $srcZip $sheetPath["Sensitivity"]
$snNsm = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
$snNsm.AddNamespace("m", $NS_M)
$nextPrio = 1
foreach ($cf in $d.SelectNodes("//m:conditionalFormatting", $snNsm)) {
  foreach ($r in $cf.SelectNodes("m:cfRule", $snNsm)) {
    $r.SetAttribute("priority", [string]$nextPrio)
    $nextPrio++
  }
}
Set-PrintFooter $d "&8xFEASO v38  |  &F" "&8Page &P of &N"
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Sensitivity"]] = Get-XmlBytes $d
Write-Output "Patched Sensitivity CF priorities (unique 1..$($nextPrio - 1)) + footer"

# 4. STAGE SUMMARY chart3.xml: hide $0.0M ticks on blank template + footer
$c3Sr = New-Object System.IO.StreamReader($srcZip.GetEntry("xl/charts/chart3.xml").Open(), [System.Text.Encoding]::UTF8)
$c3Txt = $c3Sr.ReadToEnd(); $c3Sr.Close()
$c3Txt = $c3Txt.Replace(
  'formatCode="&quot;$&quot;#,##0.0,,&quot;M&quot;"',
  'formatCode="[&gt;=100000]&quot;$&quot;#,##0.0,,&quot;M&quot;;[&lt;=-100000](&quot;$&quot;#,##0.0,,&quot;M&quot;);&quot;&quot;"'
)
$patchedParts["xl/charts/chart3.xml"] = [System.Text.Encoding]::UTF8.GetBytes($c3Txt)

$d = Load-XmlFromZip $srcZip $sheetPath["Stage Summary"]
Set-PrintFooter $d "&8xFEASO v38  |  &F" "&8Page &P of &N"
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Stage Summary"]] = Get-XmlBytes $d
Write-Output "Patched Stage Summary chart3.xml blank-zero Y-axis + footer"

# 5. GANTT: compact 8-swatch legend inside Cols H..Z (Rows 3 & 4) + dedupe stage headers + footer
$d = Load-XmlFromZip $srcZip $sheetPath["Gantt"]
# Capture existing swatch styles 95..102 and clear old positions
foreach ($oldCol in @("S","T","AD","AE","AO","AP","AZ","BA","BK","BL","BV","BW","CG","CH")) {
  Clear-Cell $d "${oldCol}3"
}
$r3 = Get-Row $d 3; if ($null -ne $r3) { $r3.SetAttribute("ht", "15"); $r3.SetAttribute("customHeight", "1") }
$r4 = Get-Row $d 4; if ($null -ne $r4) { $r4.SetAttribute("ht", "15"); $r4.SetAttribute("customHeight", "1") }
$legendSpecs = @(
  @(3, "H", "I", "95",  "Land & acq"),
  @(3, "M", "N", "96",  "Prof. Fees"),
  @(3, "R", "S", "97",  "Civil"),
  @(3, "W", "X", "98",  "Statutory"),
  @(4, "H", "I", "99",  "Marketing"),
  @(4, "M", "N", "100", "Holding"),
  @(4, "R", "S", "101", "Finance"),
  @(4, "W", "X", "102", "Revenue")
)
foreach ($ls in $legendSpecs) {
  $rn = $ls[0]; $swCol = $ls[1]; $lblCol = $ls[2]; $swStyle = $ls[3]; $lbl = $ls[4]
  $swC = Ensure-Cell $d $rn $swCol $swStyle
  $swC.SetAttribute("s", $swStyle)
  $lbC = Ensure-Cell $d $rn $lblCol "10"
  $lbC.SetAttribute("s", "10")
  Set-CellInlineKeepStyle $d "${lblCol}${rn}" $lbl
}
# Upgrade all 50 stage banner formulas B16, B21, ..., B261
for ($n = 1; $n -le 50; $n++) {
  $bRow = 11 + $n * 5
  $revRow = 6 + $n
  Set-CellFormulaKeepStyle $d "B$bRow" ('IF(UPPER(TRIM(Revenue!C' + $revRow + '&""))="STAGE ' + $n + '","STAGE ' + $n + '","STAGE ' + $n + ' - "&Revenue!C' + $revRow + ')') "str"
}
Set-PrintFooter $d "&8xFEASO v38  |  &F" "&8Page &P of &N"
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Gantt"]] = Get-XmlBytes $d
Write-Output "Patched Gantt compact 8-swatch legend (Cols H..Z) + 50 stage banners + footer"

# 6. USER GUIDE: v38 badge + real Mint/Forest Green swatch on B17 + clean G26/D33
$mintStyle = Add-MintSwatchStyle $stDoc 246
$d = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
Set-CellInlineKeepStyle $d "H2" "v38  |  xFEASO"
$b17 = Get-Cell $d "B17"
if ($null -ne $b17) { $b17.SetAttribute("s", [string]$mintStyle) }
Set-CellInlineKeepStyle $d "G26" "Push Standard Fees / Critical Path links via xFEASO sidebar."
Set-CellInlineKeepStyle $d "D33" "Up to 240-month consolidated cash flow (Category | GL | Line) with stage filter (C5)."
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["User Guide"]] = Get-XmlBytes $d
Write-Output "Patched User Guide v38 + Mint swatch + sidebar copy"

# 7. GL CODES: extend DEFAULT CODES header bar to F4:G4 + suppress green text-number triangles
$d = Load-XmlFromZip $srcZip $sheetPath["GL Codes"]
foreach ($cl in @("F","G")) {
  $hc = Ensure-Cell $d 4 $cl "40"
  $hc.SetAttribute("s", "40")
}
Add-IgnoredError $d "B10:B120" $true $false
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["GL Codes"]] = Get-XmlBytes $d
Write-Output "Patched GL Codes header bar F4:G4 + ignoredErrors"

# 8. LOANS: suppress green error triangles on facility names/formulas
$d = Load-XmlFromZip $srcZip $sheetPath["Loans"]
Add-IgnoredError $d "C14:C33" $true $true
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Loans"]] = Get-XmlBytes $d
Write-Output "Patched Loans ignoredErrors"

# 9. COSTS: bump V1='v38' + fill white spacer cells above section headers with #F0F0ED canvas style
$d = Load-XmlFromZip $srcZip $sheetPath["Costs"]
Set-CellInlineKeepStyle $d "V1" "v38"
$canvasCell = Get-Cell $d "C249"
$canvasStyle = if ($null -ne $canvasCell) { $canvasCell.GetAttribute("s") } else { "" }
if ($canvasStyle -ne "") {
  foreach ($addr in @("B249","B255","B562","S562","B869","S869","B1176","S1176","B1212","D1212","S1212","B1249","S1249")) {
    $cc = Get-Cell $d $addr
    if ($null -ne $cc) { $cc.SetAttribute("s", $canvasStyle) }
  }
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Costs"]] = Get-XmlBytes $d
Write-Output "Patched Costs V1='v38' + canvas spacer cells"

# 10. Print footers on Summary, Chart, Cashflow
foreach ($sn in @("Summary","Chart","Cashflow")) {
  $d = Load-XmlFromZip $srcZip $sheetPath[$sn]
  Set-PrintFooter $d "&8xFEASO v38  |  &F" "&8Page &P of &N"
  Sort-WorksheetChildren $d
  $patchedParts[$sheetPath[$sn]] = Get-XmlBytes $d
}
Write-Output "Added running monochrome print footers on Summary, Chart, Cashflow"

# Save patched styles.xml
$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc

if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
$outFs = New-Object System.IO.FileStream($OutPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$dstZip = New-Object System.IO.Compression.ZipArchive($outFs, [System.IO.Compression.ZipArchiveMode]::Create)

foreach ($entry in $srcZip.Entries) {
  $newEntry = $dstZip.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
  $dstStream = $newEntry.Open()
  if ($patchedParts.ContainsKey($entry.FullName)) {
    $bytes = $patchedParts[$entry.FullName]
    $dstStream.Write($bytes, 0, $bytes.Length)
  } else {
    $srcStream = $entry.Open()
    $srcStream.CopyTo($dstStream)
    $srcStream.Close()
  }
  $dstStream.Close()
}

$dstZip.Dispose(); $outFs.Close()
$srcZip.Dispose(); $inFs.Close()
Write-Output "SUCCESS: Wrote $OutPath"
