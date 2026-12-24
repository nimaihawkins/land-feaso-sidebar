param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v41.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v42.xlsx"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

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

function Col-ToIdx([string]$col) {
  $n = 0
  foreach ($ch in $col.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
  return $n
}

function Idx-ToCol([int]$idx) {
  $s = ""; $n = $idx
  while ($n -gt 0) {
    $rem = [int](($n - 1) % 26)
    $s = [char]([int](65 + $rem)) + $s
    $n = [int][math]::Floor(($n - 1) / 26)
  }
  return $s
}

function Ensure-Cell([xml]$doc, [int]$rn, [string]$colL, [string]$styleIdx = "") {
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
    if ($styleIdx -ne "") { $c.SetAttribute("s", $styleIdx) }
    $tIdx = Col-ToIdx $colL
    $inserted = $false
    foreach ($ex in @($row.SelectNodes("m:c", $nsm))) {
      $er = $ex.GetAttribute("r") -replace '\d+', ''
      if ((Col-ToIdx $er) -gt $tIdx) {
        [void]$row.InsertBefore($c, $ex)
        $inserted = $true
        break
      }
    }
    if (-not $inserted) { [void]$row.AppendChild($c) }
  } elseif ($styleIdx -ne "") {
    $c.SetAttribute("s", $styleIdx)
  }
  return $c
}

function Set-CellText([xml]$doc, [int]$rn, [string]$colL, [string]$text, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.SetAttribute("t", "inlineStr")
  $isEl = $doc.CreateElement("is", $NS_M)
  $tEl = $doc.CreateElement("t", $NS_M)
  if ($text -match '^\s|\s$') { $tEl.SetAttribute("xml:space", "preserve") }
  $tEl.InnerText = $text
  [void]$isEl.AppendChild($tEl)
  [void]$c.AppendChild($isEl)
}

function Set-CellFormula([xml]$doc, [int]$rn, [string]$colL, [string]$formula, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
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

$stNsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
$stNsm.AddNamespace("m", $NS_M)

$fillsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:fills", $stNsm)
$bordersEl = $stDoc.SelectSingleNode("//m:styleSheet/m:borders", $stNsm)
$fontsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:fonts", $stNsm)
$xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $stNsm)

function Add-SolidFill([string]$argb) {
  $f = $stDoc.CreateElement("fill", $NS_M)
  $pf = $stDoc.CreateElement("patternFill", $NS_M)
  $pf.SetAttribute("patternType", "solid")
  $fg = $stDoc.CreateElement("fgColor", $NS_M)
  $fg.SetAttribute("rgb", $argb)
  [void]$pf.AppendChild($fg)
  [void]$f.AppendChild($pf)
  [void]$fillsEl.AppendChild($f)
  $id = $fillsEl.SelectNodes("m:fill", $stNsm).Count - 1
  $fillsEl.SetAttribute("count", [string]($id + 1))
  return $id
}

function Add-BorderSides([int]$baseBorderId, [hashtable]$sides) {
  $sideOrder = @("left","right","top","bottom","diagonal")
  $clone = $bordersEl.SelectNodes("m:border", $stNsm)[$baseBorderId].CloneNode($true)
  foreach ($sName in $sides.Keys) {
    $spec = $sides[$sName] # @($style, $rgb)
    $el = $clone.SelectSingleNode("m:$sName", $stNsm)
    if ($null -eq $el) {
      $el = $stDoc.CreateElement($sName, $NS_M)
      [void]$clone.AppendChild($el)
    }
    while ($el.HasChildNodes) { [void]$el.RemoveChild($el.FirstChild) }
    $el.SetAttribute("style", $spec[0])
    $col = $stDoc.CreateElement("color", $NS_M)
    $col.SetAttribute("rgb", $spec[1])
    [void]$el.AppendChild($col)
  }
  $nodes = @($clone.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
  $sorted = $nodes | Sort-Object { $idx = [array]::IndexOf($sideOrder, $_.LocalName); if ($idx -ge 0) { $idx } else { 99 } }
  foreach ($n in $sorted) { [void]$clone.AppendChild($n) }
  [void]$bordersEl.AppendChild($clone)
  $id = $bordersEl.SelectNodes("m:border", $stNsm).Count - 1
  $bordersEl.SetAttribute("count", [string]($id + 1))
  return $id
}

function Add-FontClone([int]$baseFontId, [string]$rgb = "", [int]$sz = -1, [int]$bold = -1) {
  $clone = $fontsEl.SelectNodes("m:font", $stNsm)[$baseFontId].CloneNode($true)
  if ($bold -eq 1 -and $null -eq $clone.SelectSingleNode("m:b", $stNsm)) {
    [void]$clone.PrependChild($stDoc.CreateElement("b", $NS_M))
  }
  if ($sz -gt 0) {
    $sEl = $clone.SelectSingleNode("m:sz", $stNsm)
    if ($null -eq $sEl) { $sEl = $stDoc.CreateElement("sz", $NS_M); [void]$clone.AppendChild($sEl) }
    $sEl.SetAttribute("val", [string]$sz)
  }
  if ($rgb -ne "") {
    $cEl = $clone.SelectSingleNode("m:color", $stNsm)
    if ($null -eq $cEl) { $cEl = $stDoc.CreateElement("color", $NS_M); [void]$clone.AppendChild($cEl) }
    $cEl.RemoveAttribute("theme"); $cEl.RemoveAttribute("indexed"); $cEl.RemoveAttribute("tint")
    $cEl.SetAttribute("rgb", $rgb)
  }
  [void]$fontsEl.AppendChild($clone)
  $id = $fontsEl.SelectNodes("m:font", $stNsm).Count - 1
  $fontsEl.SetAttribute("count", [string]($id + 1))
  return $id
}

function Clone-Xf([int]$baseXf, [int]$fillId = -1, [int]$borderId = -1, [int]$fontId = -1, [int]$nfId = -1, [string]$hAlign = "") {
  $clone = $xfsEl.SelectNodes("m:xf", $stNsm)[$baseXf].CloneNode($true)
  if ($fillId -ge 0) { $clone.SetAttribute("fillId", [string]$fillId); $clone.SetAttribute("applyFill", "1") }
  if ($borderId -ge 0) { $clone.SetAttribute("borderId", [string]$borderId); $clone.SetAttribute("applyBorder", "1") }
  if ($fontId -ge 0) { $clone.SetAttribute("fontId", [string]$fontId); $clone.SetAttribute("applyFont", "1") }
  if ($nfId -ge 0) { $clone.SetAttribute("numFmtId", [string]$nfId); $clone.SetAttribute("applyNumberFormat", "1") }
  if ($hAlign -ne "") {
    $clone.SetAttribute("applyAlignment", "1")
    $al = $clone.SelectSingleNode("m:alignment", $stNsm)
    if ($null -eq $al) {
      $al = $stDoc.CreateElement("alignment", $NS_M)
      $pr = $clone.SelectSingleNode("m:protection", $stNsm)
      $ex = $clone.SelectSingleNode("m:extLst", $stNsm)
      if ($null -ne $pr) { [void]$clone.InsertBefore($al, $pr) }
      elseif ($null -ne $ex) { [void]$clone.InsertBefore($al, $ex) }
      else { [void]$clone.AppendChild($al) }
    }
    $al.SetAttribute("horizontal", $hAlign)
    $al.SetAttribute("vertical", "center")
  }
  [void]$xfsEl.AppendChild($clone)
  $id = $xfsEl.SelectNodes("m:xf", $stNsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($id + 1))
  return $id
}

# Create v42 executive fills & borders
$fillEmeraldSoft = Add-SolidFill "FFECFDF5"
$fillZebraMist   = Add-SolidFill "FFF7F9F8"
$fillRollupBg    = Add-SolidFill "FF26332D"

$bdrEmeraldBot   = Add-BorderSides 0 @{ "bottom" = @("medium", "FF107C41") }
$bdrSensBox      = Add-BorderSides 0 @{ "left" = @("medium", "FF1B2420"); "right" = @("medium", "FF1B2420"); "top" = @("medium", "FF1B2420"); "bottom" = @("medium", "FF1B2420") }
$bdrKpiMid       = Add-BorderSides 0 @{ "bottom" = @("thin", "FFA7F3D0") }
$bdrKpiTop       = Add-BorderSides 0 @{ "top" = @("thin", "FF107C41"); "bottom" = @("thin", "FFA7F3D0") }
$bdrKpiBot       = Add-BorderSides 0 @{ "bottom" = @("medium", "FF107C41") }

$fontRollupLbl   = Add-FontClone 12 "FFA7F3D0" 8 1
$fontRollupVal   = Add-FontClone 12 "FFFFFFFF" 10 1
$fontBannerSub   = Add-FontClone 22 "FFFFFFFF" 9 1

# Caches for cloned xfs
$bannerCache = @{}
function Get-EmeraldBannerXf([int]$baseXf) {
  if ($bannerCache.ContainsKey($baseXf)) { return $bannerCache[$baseXf] }
  $x = Clone-Xf $baseXf -1 $bdrEmeraldBot
  $bannerCache[$baseXf] = $x
  return $x
}

$kpiCache = @{}
function Get-KpiXf([int]$baseXf, [int]$rowPos) {
  $key = "$baseXf|$rowPos"
  if ($kpiCache.ContainsKey($key)) { return $kpiCache[$key] }
  $bdr = if ($rowPos -eq 41) { $bdrKpiTop } elseif ($rowPos -eq 44) { $bdrKpiBot } else { $bdrKpiMid }
  $x = Clone-Xf $baseXf $fillEmeraldSoft $bdr
  $kpiCache[$key] = $x
  return $x
}

$cfRecCache = @{}
function Get-CfRecXf([int]$baseXf) {
  if ($cfRecCache.ContainsKey($baseXf)) { return $cfRecCache[$baseXf] }
  $x = Clone-Xf $baseXf $fillEmeraldSoft $bdrKpiTop
  $cfRecCache[$baseXf] = $x
  return $x
}

$zebraCache = @{}
function Get-ZebraXf([int]$baseXf) {
  if ($zebraCache.ContainsKey($baseXf)) { return $zebraCache[$baseXf] }
  $x = Clone-Xf $baseXf $fillZebraMist
  $zebraCache[$baseXf] = $x
  return $x
}

# Costs R1:R2 Executive Roll-Up Mini-Strip styles
$sRollLbl = [string](Clone-Xf 32 $fillRollupBg $bdrEmeraldBot $fontRollupLbl 0 "right")
$sRollCur = [string](Clone-Xf 32 $fillRollupBg $bdrEmeraldBot $fontRollupVal 176 "right")
$sRollLblPlain = [string](Clone-Xf 32 $fillRollupBg -1 $fontRollupLbl 0 "right")
$sRollCurPlain = [string](Clone-Xf 32 $fillRollupBg -1 $fontRollupVal 176 "right")

# Sensitivity center box styles (G22=208, G31=211)
$sSensG22 = [string](Clone-Xf 208 -1 $bdrSensBox)
$sSensG31 = [string](Clone-Xf 211 -1 $bdrSensBox)

$patchedParts = @{}

# ==============================================================================
# PART 1: SUMMARY (sheet2.xml) - EMERALD BANNERS, KPI BAND, 1-PAGE PRINT FIT
# ==============================================================================
$sumDoc = Load-XmlFromZip $srcZip $sheetPath["Summary"]
$sumNsm = New-Object System.Xml.XmlNamespaceManager($sumDoc.NameTable)
$sumNsm.AddNamespace("m", $NS_M)

foreach ($brn in @(16, 26, 40, 46)) {
  for ($ci = 3; $ci -le 11; $ci++) {
    $colL = Idx-ToCol $ci
    $c = Ensure-Cell $sumDoc $brn $colL
    $b = if ($c.GetAttribute("s") -ne "") { [int]$c.GetAttribute("s") } else { 13 }
    $c.SetAttribute("s", [string](Get-EmeraldBannerXf $b))
  }
}

foreach ($krn in @(41, 42, 43, 44)) {
  for ($ci = 4; $ci -le 11; $ci++) {
    $colL = Idx-ToCol $ci
    $c = Ensure-Cell $sumDoc $krn $colL
    $b = if ($c.GetAttribute("s") -ne "") { [int]$c.GetAttribute("s") } else { 15 }
    $c.SetAttribute("s", [string](Get-KpiXf $b $krn))
  }
}

# Guarantee 1-page A4 board-ready print setup
$sp = $sumDoc.SelectSingleNode("//m:worksheet/m:sheetPr", $sumNsm)
if ($null -eq $sp) { $sp = $sumDoc.CreateElement("sheetPr", $NS_M); [void]$sumDoc.DocumentElement.PrependChild($sp) }
$psp = $sp.SelectSingleNode("m:pageSetUpPr", $sumNsm)
if ($null -eq $psp) { $psp = $sumDoc.CreateElement("pageSetUpPr", $NS_M); [void]$sp.AppendChild($psp) }
$psp.SetAttribute("fitToPage", "1")

$ps = $sumDoc.SelectSingleNode("//m:worksheet/m:pageSetup", $sumNsm)
if ($null -ne $ps) {
  $ps.SetAttribute("paperSize", "9")
  $ps.SetAttribute("orientation", "portrait")
  $ps.SetAttribute("fitToWidth", "1")
  $ps.SetAttribute("fitToHeight", "1")
  $ps.RemoveAttribute("scale")
}
Sort-WorksheetChildren $sumDoc
$patchedParts[$sheetPath["Summary"]] = Get-XmlBytes $sumDoc
Write-Output "Summary upgraded (emerald banners, KPI highlight band, 1-page A4 fit)"

# ==============================================================================
# PART 2: COSTS (sheet4.xml) - EMERALD BANNERS, LIVE ROLL-UP STRIP, V42 TAG
# ==============================================================================
$cDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
$cNsm = New-Object System.Xml.XmlNamespaceManager($cDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)

foreach ($brn in @(3, 125, 256, 563, 870, 1177, 1213, 1250)) {
  for ($ci = 2; $ci -le 16; $ci++) {
    $colL = Idx-ToCol $ci
    $c = Ensure-Cell $cDoc $brn $colL
    $b = if ($c.GetAttribute("s") -ne "") { [int]$c.GetAttribute("s") } else { 45 }
    $c.SetAttribute("s", [string](Get-EmeraldBannerXf $b))
  }
}

# Remove conflicting merge I2:N2 -> resize to I2:M2 and merge O1:P1 / O2:P2 for clean roll-up strip
$mcs = $cDoc.SelectSingleNode("//m:mergeCells", $cNsm)
if ($null -ne $mcs) {
  $mI2N2 = $mcs.SelectSingleNode("m:mergeCell[@ref='I2:N2']", $cNsm)
  if ($null -ne $mI2N2) { $mI2N2.SetAttribute("ref", "I2:M2") }
  foreach ($mRef in @("O1:P1","O2:P2")) {
    if ($null -eq $mcs.SelectSingleNode("m:mergeCell[@ref='$mRef']", $cNsm)) {
      $nm = $cDoc.CreateElement("mergeCell", $NS_M)
      $nm.SetAttribute("ref", $mRef)
      [void]$mcs.AppendChild($nm)
    }
  }
  $mcs.SetAttribute("count", [string]($mcs.SelectNodes("m:mergeCell", $cNsm).Count))
}

Set-CellText    $cDoc 1 "N" "TOTAL COSTS (EX GST)" $sRollLblPlain
Set-CellFormula $cDoc 1 "O" "Summary!H38" $sRollCurPlain
Set-CellText    $cDoc 1 "P" "" $sRollLblPlain
Set-CellText    $cDoc 2 "N" "COST PER LOT" $sRollLbl
Set-CellFormula $cDoc 2 "O" "IF(Rev_TotLots=0,0,Summary!H38/Rev_TotLots)" $sRollCur
Set-CellText    $cDoc 2 "P" "" $sRollLbl

# Costs!V1 = v42
Set-CellText $cDoc 1 "V" "v42" "32"
Sort-WorksheetChildren $cDoc
$patchedParts[$sheetPath["Costs"]] = Get-XmlBytes $cDoc
Write-Output "Costs upgraded (emerald banners, live N1:O2 roll-up strip, v42 tag)"

# ==============================================================================
# PART 3: SENSITIVITY (sheet17.xml) - 3-COLOR HEATMAPS + BASE CASE BOX
# ==============================================================================
$sensDoc = Load-XmlFromZip $srcZip $sheetPath["Sensitivity"]
$sensNsm = New-Object System.Xml.XmlNamespaceManager($sensDoc.NameTable)
$sensNsm.AddNamespace("m", $NS_M)

$maxPri = 1
foreach ($cr in $sensDoc.SelectNodes("//m:conditionalFormatting/m:cfRule", $sensNsm)) {
  $p = [int]$cr.GetAttribute("priority")
  if ($p -gt $maxPri) { $maxPri = $p }
}

function Add-ColorScaleCF([string]$sqref, [int]$pri) {
  $cf = $sensDoc.CreateElement("conditionalFormatting", $NS_M)
  $cf.SetAttribute("sqref", $sqref)
  $cr = $sensDoc.CreateElement("cfRule", $NS_M)
  $cr.SetAttribute("type", "colorScale")
  $cr.SetAttribute("priority", [string]$pri)
  $cs = $sensDoc.CreateElement("colorScale", $NS_M)

  $cfvo1 = $sensDoc.CreateElement("cfvo", $NS_M); $cfvo1.SetAttribute("type", "min"); [void]$cs.AppendChild($cfvo1)
  $cfvo2 = $sensDoc.CreateElement("cfvo", $NS_M); $cfvo2.SetAttribute("type", "percentile"); $cfvo2.SetAttribute("val", "50"); [void]$cs.AppendChild($cfvo2)
  $cfvo3 = $sensDoc.CreateElement("cfvo", $NS_M); $cfvo3.SetAttribute("type", "max"); [void]$cs.AppendChild($cfvo3)

  $c1 = $sensDoc.CreateElement("color", $NS_M); $c1.SetAttribute("rgb", "FFFCA5A5"); [void]$cs.AppendChild($c1)
  $c2 = $sensDoc.CreateElement("color", $NS_M); $c2.SetAttribute("rgb", "FFFFFFFF"); [void]$cs.AppendChild($c2)
  $c3 = $sensDoc.CreateElement("color", $NS_M); $c3.SetAttribute("rgb", "FF86EFAC"); [void]$cs.AppendChild($c3)

  [void]$cr.AppendChild($cs)
  [void]$cf.AppendChild($cr)
  [void]$sensDoc.DocumentElement.AppendChild($cf)
}

Add-ColorScaleCF "D20:J25" ($maxPri + 2)
# Blank-template white guard for D29:J34 (matches D20:J25 dxfId=84 stopIfTrue=1)
$cfGuard = $sensDoc.CreateElement("conditionalFormatting", $NS_M)
$cfGuard.SetAttribute("sqref", "D29:J34")
$crGuard = $sensDoc.CreateElement("cfRule", $NS_M)
$crGuard.SetAttribute("type", "expression")
$crGuard.SetAttribute("dxfId", "84")
$crGuard.SetAttribute("priority", [string]($maxPri + 1))
$crGuard.SetAttribute("stopIfTrue", "1")
$fGuard = $sensDoc.CreateElement("formula", $NS_M)
$fGuard.InnerText = "Summary!`$H`$24=0"
[void]$crGuard.AppendChild($fGuard)
$crCs = $sensDoc.CreateElement("cfRule", $NS_M)
$crCs.SetAttribute("type", "colorScale")
$crCs.SetAttribute("priority", [string]($maxPri + 3))
$cs2 = $sensDoc.CreateElement("colorScale", $NS_M)
$g1 = $sensDoc.CreateElement("cfvo", $NS_M); $g1.SetAttribute("type", "min"); [void]$cs2.AppendChild($g1)
$g2 = $sensDoc.CreateElement("cfvo", $NS_M); $g2.SetAttribute("type", "percentile"); $g2.SetAttribute("val", "50"); [void]$cs2.AppendChild($g2)
$g3 = $sensDoc.CreateElement("cfvo", $NS_M); $g3.SetAttribute("type", "max"); [void]$cs2.AppendChild($g3)
$k1 = $sensDoc.CreateElement("color", $NS_M); $k1.SetAttribute("rgb", "FFFCA5A5"); [void]$cs2.AppendChild($k1)
$k2 = $sensDoc.CreateElement("color", $NS_M); $k2.SetAttribute("rgb", "FFFFFFFF"); [void]$cs2.AppendChild($k2)
$k3 = $sensDoc.CreateElement("color", $NS_M); $k3.SetAttribute("rgb", "FF86EFAC"); [void]$cs2.AppendChild($k3)
[void]$crCs.AppendChild($cs2)
[void]$cfGuard.AppendChild($crGuard)
[void]$cfGuard.AppendChild($crCs)
[void]$sensDoc.DocumentElement.AppendChild($cfGuard)

# Bold charcoal frame around Base Case center cells (G22 and G31)
$g22 = $sensDoc.SelectSingleNode("//m:sheetData/m:row[@r='22']/m:c[@r='G22']", $sensNsm)
if ($null -ne $g22) { $g22.SetAttribute("s", $sSensG22) }
$g31 = $sensDoc.SelectSingleNode("//m:sheetData/m:row[@r='31']/m:c[@r='G31']", $sensNsm)
if ($null -ne $g31) { $g31.SetAttribute("s", $sSensG31) }

Sort-WorksheetChildren $sensDoc
$patchedParts[$sheetPath["Sensitivity"]] = Get-XmlBytes $sensDoc
Write-Output "Sensitivity upgraded (3-color risk heatmaps + Base Case center boxes)"

# ==============================================================================
# PART 4: CASHFLOW (sheet13.xml) - CLEAN K5 HINT + SOFT EMERALD NET RECEIPTS
# ==============================================================================
$cfDoc = Load-XmlFromZip $srcZip $sheetPath["Cashflow"]
$cfNsm = New-Object System.Xml.XmlNamespaceManager($cfDoc.NameTable)
$cfNsm.AddNamespace("m", $NS_M)

$cfK5 = $cfDoc.SelectSingleNode("//m:sheetData/m:row[@r='5']/m:c[@r='K5']", $cfNsm)
$cfK5St = if ($null -ne $cfK5) { $cfK5.GetAttribute("s") } else { "" }
Set-CellText $cfDoc 5 "K" "Filter by Stage (C5) or switch detail View (E5: Category | GL | Line) - or use the xFEASO sidebar." $cfK5St

# Highlight NET RECEIPTS Row 11 across ALL columns (B..IP = 2..250), preserving existing number formats!
$cfR11 = $cfDoc.SelectSingleNode("//m:sheetData/m:row[@r='11']", $cfNsm)
if ($null -ne $cfR11) {
  for ($ci = 2; $ci -le 250; $ci++) {
    $colL = Idx-ToCol $ci
    $c = Ensure-Cell $cfDoc 11 $colL
    $b = if ($c.GetAttribute("s") -ne "") { [int]$c.GetAttribute("s") } else { 15 }
    $c.SetAttribute("s", [string](Get-CfRecXf $b))
  }
}
Sort-WorksheetChildren $cfDoc
$patchedParts[$sheetPath["Cashflow"]] = Get-XmlBytes $cfDoc
Write-Output "Cashflow upgraded (clean K5 hint, soft-emerald NET RECEIPTS row)"

# ==============================================================================
# PART 5: STAGE SUMMARY (sheet16.xml) - ZEBRA STRIPING ON EVEN STAGE ROWS
# ==============================================================================
$ssDoc2 = Load-XmlFromZip $srcZip $sheetPath["Stage Summary"]
$ssNsm2 = New-Object System.Xml.XmlNamespaceManager($ssDoc2.NameTable)
$ssNsm2.AddNamespace("m", $NS_M)
for ($rn = 7; $rn -le 55; $rn += 2) {
  $row = $ssDoc2.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $ssNsm2)
  if ($null -eq $row) { continue }
  for ($ci = 2; $ci -le 11; $ci++) {
    $colL = Idx-ToCol $ci
    $c = $row.SelectSingleNode("m:c[@r='$colL$rn']", $ssNsm2)
    if ($null -ne $c -and $c.GetAttribute("s") -ne "") {
      $b = [int]$c.GetAttribute("s")
      $c.SetAttribute("s", [string](Get-ZebraXf $b))
    }
  }
}
Sort-WorksheetChildren $ssDoc2
$patchedParts[$sheetPath["Stage Summary"]] = Get-XmlBytes $ssDoc2
Write-Output "Stage Summary upgraded (mist zebra striping)"

# ==============================================================================
# PART 6: VERSION TAGS (User Guide H2 + JV Waterfall footer) & SAVE STYLES
# ==============================================================================
$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
$ugNsm = New-Object System.Xml.XmlNamespaceManager($ugDoc.NameTable)
$ugNsm.AddNamespace("m", $NS_M)
$ugH2 = $ugDoc.SelectSingleNode("//m:sheetData/m:row[@r='2']/m:c[@r='H2']", $ugNsm)
$ugH2St = if ($null -ne $ugH2) { $ugH2.GetAttribute("s") } else { "" }
Set-CellText $ugDoc 2 "H" "v42  |  xFEASO" $ugH2St
Sort-WorksheetChildren $ugDoc
$patchedParts[$sheetPath["User Guide"]] = Get-XmlBytes $ugDoc

$jvDoc = Load-XmlFromZip $srcZip $sheetPath["JV Waterfall"]
$jvNsm = New-Object System.Xml.XmlNamespaceManager($jvDoc.NameTable)
$jvNsm.AddNamespace("m", $NS_M)
$jvFooter = $jvDoc.SelectSingleNode("//m:headerFooter/m:oddFooter", $jvNsm)
if ($null -ne $jvFooter) {
  $jvFooter.InnerText = $jvFooter.InnerText -replace 'v41', 'v42'
}
Sort-WorksheetChildren $jvDoc
$patchedParts[$sheetPath["JV Waterfall"]] = Get-XmlBytes $jvDoc

$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc

# ==============================================================================
# PART 7: WRITE OUTPUT XLSX
# ==============================================================================
if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
$outFs = New-Object System.IO.FileStream($OutPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$outZip = New-Object System.IO.Compression.ZipArchive($outFs, [System.IO.Compression.ZipArchiveMode]::Create)

foreach ($entry in $srcZip.Entries) {
  $newEntry = $outZip.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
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

$outZip.Dispose(); $outFs.Close()
$srcZip.Dispose(); $inFs.Close()
Write-Output "SUCCESS: Wrote $OutPath ($($patchedParts.Count) patched parts)"
