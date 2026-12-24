param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v40.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v41.xlsx"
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

function Set-TabColor([xml]$doc, [string]$argb) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $sp = $doc.SelectSingleNode("//m:worksheet/m:sheetPr", $nsm)
  if ($null -eq $sp) {
    $sp = $doc.CreateElement("sheetPr", $NS_M)
    [void]$doc.DocumentElement.PrependChild($sp)
  }
  $tc = $sp.SelectSingleNode("m:tabColor", $nsm)
  if ($null -eq $tc) {
    $tc = $doc.CreateElement("tabColor", $NS_M)
    [void]$sp.PrependChild($tc)
  }
  $tc.RemoveAttribute("theme")
  $tc.RemoveAttribute("tint")
  $tc.RemoveAttribute("indexed")
  $tc.SetAttribute("rgb", $argb)
}

function Set-IgnoredErrors([xml]$doc, [string]$sqref) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $existing = $doc.SelectSingleNode("//m:worksheet/m:ignoredErrors", $nsm)
  if ($null -ne $existing) {
    [void]$existing.ParentNode.RemoveChild($existing)
  }
  $ies = $doc.CreateElement("ignoredErrors", $NS_M)
  $ie = $doc.CreateElement("ignoredError", $NS_M)
  $ie.SetAttribute("sqref", $sqref)
  $ie.SetAttribute("formula", "1")
  $ie.SetAttribute("numberStoredAsText", "1")
  $ie.SetAttribute("omittedCells", "1")
  $ie.SetAttribute("unlockedFormulaCells", "1")
  [void]$ies.AppendChild($ie)
  [void]$doc.DocumentElement.AppendChild($ies)
  Sort-WorksheetChildren $doc
}

function Set-RowHeightRange([xml]$doc, [int]$rMin, [int]$rMax, [double]$minHt, [int[]]$skipRows = @()) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  foreach ($row in $doc.SelectNodes("//m:sheetData/m:row", $nsm)) {
    $rn = [int]$row.GetAttribute("r")
    if ($rn -lt $rMin -or $rn -gt $rMax) { continue }
    if ($skipRows -contains $rn) { continue }
    if ($row.GetAttribute("hidden") -eq "1") { continue }
    $cur = 0.0
    $htStr = $row.GetAttribute("ht")
    if ($htStr -ne "") { [void][double]::TryParse($htStr, [ref]$cur) }
    if ($cur -lt $minHt) {
      $row.SetAttribute("ht", ([string]$minHt))
      $row.SetAttribute("customHeight", "1")
    }
  }
}

function Clone-BorderWithOuter([xml]$stDoc, [int]$baseIdx, [string]$side, [string]$style, [string]$rgb) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $bordersEl = $stDoc.SelectSingleNode("//m:styleSheet/m:borders", $nsm)
  $clone = $bordersEl.SelectNodes("m:border", $nsm)[$baseIdx].CloneNode($true)
  # Strict CT_Border order: left, right, top, bottom, diagonal
  $sideOrder = @("left","right","top","bottom","diagonal")
  $el = $clone.SelectSingleNode("m:$side", $nsm)
  if ($null -eq $el) {
    $el = $stDoc.CreateElement($side, $NS_M)
    [void]$clone.AppendChild($el)
  }
  while ($el.HasChildNodes) { [void]$el.RemoveChild($el.FirstChild) }
  $el.SetAttribute("style", $style)
  $col = $stDoc.CreateElement("color", $NS_M)
  $col.SetAttribute("rgb", $rgb)
  [void]$el.AppendChild($col)
  # Ensure strict child order inside <border>
  $nodes = @($clone.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
  $sorted = $nodes | Sort-Object { $idx = [array]::IndexOf($sideOrder, $_.LocalName); if ($idx -ge 0) { $idx } else { 99 } }
  foreach ($n in $sorted) { [void]$clone.AppendChild($n) }
  [void]$bordersEl.AppendChild($clone)
  $newId = $bordersEl.SelectNodes("m:border", $nsm).Count - 1
  $bordersEl.SetAttribute("count", [string]($newId + 1))
  return $newId
}

function Clone-XfWithBorder([xml]$stDoc, [int]$baseXfIdx, [int]$borderId) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $clone = $xfsEl.SelectNodes("m:xf", $nsm)[$baseXfIdx].CloneNode($true)
  $clone.SetAttribute("borderId", [string]$borderId)
  $clone.SetAttribute("applyBorder", "1")
  [void]$xfsEl.AppendChild($clone)
  $newIdx = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($newIdx + 1))
  return $newIdx
}

function Get-CellText($c, [string[]]$sst) {
  if ($null -eq $c) { return "" }
  $t = $c.GetAttribute("t")
  if ($t -eq "s") {
    $v = $c.SelectSingleNode("*[local-name()='v']")
    if ($null -ne $v -and $v.InnerText -ne "") { return $sst[[int]$v.InnerText] }
    return ""
  } elseif ($t -eq "inlineStr") {
    $is = $c.SelectSingleNode("*[local-name()='is']")
    if ($null -ne $is) { return $is.InnerText }
    return ""
  }
  return ""
}

Write-Output "Reading $InPath (FileShare.ReadWrite)..."
$inFs = New-Object System.IO.FileStream($InPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$srcZip = New-Object System.IO.Compression.ZipArchive($inFs, [System.IO.Compression.ZipArchiveMode]::Read)

$wbDoc = Load-XmlFromZip $srcZip "xl/workbook.xml"
$relsDoc = Load-XmlFromZip $srcZip "xl/_rels/workbook.xml.rels"
$stDoc = Load-XmlFromZip $srcZip "xl/styles.xml"
$ssDoc = Load-XmlFromZip $srcZip "xl/sharedStrings.xml"

$sst = @()
foreach ($si in $ssDoc.SelectNodes("//*[local-name()='si']")) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($t in $si.SelectNodes(".//*[local-name()='t']")) { [void]$sb.Append($t.InnerText) }
  $sst += $sb.ToString()
}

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

# ==============================================================================
# PART 1: ARCHITECTURAL SLATE + xFEASO EMERALD PALETTE IN xl/styles.xml
# ==============================================================================
$stNsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
$stNsm.AddNamespace("m", $NS_M)
$fills = $stDoc.SelectNodes("//m:styleSheet/m:fills/m:fill", $stNsm)

function Set-FillRgb([int]$idx, [string]$rgb) {
  if ($idx -lt $fills.Count) {
    $fg = $fills[$idx].SelectSingleNode("m:patternFill/m:fgColor", $stNsm)
    if ($null -ne $fg) {
      $fg.RemoveAttribute("theme")
      $fg.RemoveAttribute("tint")
      $fg.SetAttribute("rgb", $rgb)
    }
  }
}

# Deep Architectural Charcoal banners (#1B2420)
foreach ($fi in @(2, 7, 21, 30, 36, 67, 71)) {
  Set-FillRgb $fi "FF1B2420"
}

# Loans facility badge palette (Land = deep slate, Construction = cohesive muted pine/emerald)
$loanPalette = @{
  42 = "FF1E293B"
  43 = "FF14532D"
  44 = "FF1E4D3B"
  45 = "FF1E3A34"
  46 = "FF234E3F"
  47 = "FF1B4332"
  48 = "FF1E4D3B"
  49 = "FF14532D"
  50 = "FF234E3F"
  51 = "FF1E3A34"
  52 = "FF1B4332"
  53 = "FF1E4D3B"
  54 = "FF14532D"
  55 = "FF234E3F"
  56 = "FF1E3A34"
  57 = "FF1B4332"
  58 = "FF1E4D3B"
  59 = "FF14532D"
  60 = "FF234E3F"
  61 = "FF1E3A34"
}
foreach ($k in $loanPalette.Keys) { Set-FillRgb $k $loanPalette[$k] }

# Refined cream input (#FFF9E6), linked mint (#E6F5EC), crisp mist grey (#F3F5F4)
foreach ($fi in @(4, 27, 35, 40, 64)) { Set-FillRgb $fi "FFFFF9E6" }
foreach ($fi in @(28, 65, 75)) { Set-FillRgb $fi "FFE6F5EC" }
foreach ($fi in @(5, 6, 22, 25, 31, 38, 69, 73)) { Set-FillRgb $fi "FFF3F5F4" }

# Also update dark slate border colors? Keep existing dark borders; add crisp JV outer borders
$jvTopLeftBdr = Clone-BorderWithOuter $stDoc 0 "left" "medium" "FF1B2420"
$jvTopRightBdr = Clone-BorderWithOuter $stDoc 0 "right" "medium" "FF1B2420"
$jvBotBdr = Clone-BorderWithOuter $stDoc 0 "bottom" "medium" "FF1B2420"
$jvTopBdr = Clone-BorderWithOuter $stDoc 0 "top" "medium" "FF1B2420"

# Cache for border-patched xfs for JV Waterfall outer frame
$xfCache = @{}
function Get-FramedXf([int]$baseXf, [string]$addSide, [string]$style, [string]$rgb) {
  $key = "$baseXf|$addSide|$style|$rgb"
  if ($xfCache.ContainsKey($key)) { return $xfCache[$key] }
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $stNsm)
  $bId = [int]($xfsEl.SelectNodes("m:xf", $stNsm)[$baseXf].GetAttribute("borderId"))
  $newBId = Clone-BorderWithOuter $stDoc $bId $addSide $style $rgb
  $newXf = Clone-XfWithBorder $stDoc $baseXf $newBId
  $xfCache[$key] = $newXf
  return $newXf
}

Write-Output "Palette updated in styles.xml (fills=$($fills.Count))"

# ==============================================================================
# PART 2: TAB COLOURS (4 LOGICAL GROUPS) + IGNORED ERRORS + ROW HEIGHTS
# ==============================================================================
$tabGroups = @{
  "User Guide"    = "FF1B2420"
  "Summary"       = "FF1B2420"
  "Chart"         = "FF1B2420"
  "Gantt"         = "FF1B2420"
  "Stage Summary" = "FF1B2420"
  "Sensitivity"   = "FF1B2420"
  "Setup"         = "FFB8922A"
  "Costs"         = "FFB8922A"
  "Revenue"       = "FFB8922A"
  "Lots"          = "FFB8922A"
  "Standard Fees" = "FFB8922A"
  "Critical Path" = "FFB8922A"
  "Loans"         = "FF107C41"
  "JV Waterfall"  = "FF107C41"
  "Cashflow"      = "FF334155"
  "Actuals"       = "FF334155"
  "Cost Report"   = "FF334155"
  "GL Codes"      = "FF334155"
}

$ieTargets = @{
  "Setup"         = "A1:AD86"
  "Costs"         = "A1:AJ1575"
  "Revenue"       = "A1:Y112"
  "Lots"          = "A1:K5010"
  "Standard Fees" = "A1:K813"
  "Critical Path" = "A1:IK154"
  "Loans"         = "B1:IW416"
  "Cashflow"      = "A1:IP1001"
  "Stage Summary" = "B1:K26"
  "Sensitivity"   = "B1:J40"
  "JV Waterfall"  = "B1:I60"
}

$sheetDocs = @{}
foreach ($nm in $sheetPath.Keys) {
  $needsTab = $tabGroups.ContainsKey($nm)
  $needsIE = $ieTargets.ContainsKey($nm)
  $needsSpecial = $nm -in @("Costs","Critical Path","JV Waterfall","User Guide","Summary","Setup","Revenue","Loans","Cashflow","Stage Summary")
  if (-not ($needsTab -or $needsIE -or $needsSpecial)) { continue }
  $d = Load-XmlFromZip $srcZip $sheetPath[$nm]
  if ($needsTab) { Set-TabColor $d $tabGroups[$nm] }
  if ($needsIE) { Set-IgnoredErrors $d $ieTargets[$nm] }
  $sheetDocs[$nm] = $d
}

# Comfortable breathing room row heights
Set-RowHeightRange $sheetDocs["Summary"] 6 44 18.0 @(14, 25, 39, 45)
Set-RowHeightRange $sheetDocs["Summary"] 48 54 18.5
Set-RowHeightRange $sheetDocs["Setup"] 5 71 18.5
Set-RowHeightRange $sheetDocs["Revenue"] 7 57 18.5
Set-RowHeightRange $sheetDocs["Loans"] 14 34 19.0
Set-RowHeightRange $sheetDocs["Cashflow"] 6 45 18.0 @(12)
Set-RowHeightRange $sheetDocs["Stage Summary"] 6 25 18.5
Set-RowHeightRange $sheetDocs["JV Waterfall"] 5 35 18.5

# Section banner breathing room on Summary
$sumNsm = New-Object System.Xml.XmlNamespaceManager($sheetDocs["Summary"].NameTable)
$sumNsm.AddNamespace("m", $NS_M)
foreach ($brn in @(16, 26, 40, 46)) {
  $r = $sheetDocs["Summary"].SelectSingleNode("//m:sheetData/m:row[@r='$brn']", $sumNsm)
  if ($null -ne $r) { $r.SetAttribute("ht", "22"); $r.SetAttribute("customHeight", "1") }
}

# ==============================================================================
# PART 3: COSTS (sheet4.xml) LEGACY BLANK-ROW SPREAD/ESCALATE FIXES + R4..R8 FILL
# ==============================================================================
$cDoc = $sheetDocs["Costs"]
$cNsm = New-Object System.Xml.XmlNamespaceManager($cDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)

$secRules = @(
  @{ Name="AcqG";  Start=128;  End=147;  KMap=@{"N"="M"}; LMap=@{"Y"="R"} },
  @{ Name="AcqC";  Start=152;  End=247;  KMap=@{"N"="M"}; LMap=@{"Y"="R"} },
  @{ Name="Prof";  Start=260;  End=559;  KMap=@{"N"="M"}; LMap=@{"Y"="R"} },
  @{ Name="Civil"; Start=567;  End=866;  KMap=@{"Y"="S"}; LMap=@{"Y"="R"} },
  @{ Name="Stat";  Start=874;  End=1173; KMap=@{"N"="M"}; LMap=@{"Y"="R"} },
  @{ Name="Mkt";   Start=1180; End=1209; KMap=@{"N"="M"}; LMap=@{"Y"="R"} },
  @{ Name="Hold";  Start=1216; End=1245; KMap=@{};        LMap=@{"Y"="R"} },
  @{ Name="Bonds"; Start=1254; End=1363; KMap=@{"N"="M"}; LMap=@{}        }
)

$kFixed = 0
$lFixed = 0
foreach ($sr in $secRules) {
  for ($rn = $sr.Start; $rn -le $sr.End; $rn++) {
    $row = $cDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $cNsm)
    if ($null -eq $row) { continue }
    if ($sr.KMap.Count -gt 0) {
      $ck = $row.SelectSingleNode("m:c[@r='K$rn']", $cNsm)
      if ($null -ne $ck) {
        $kv = Get-CellText $ck $sst
        if ($sr.KMap.ContainsKey($kv)) {
          $stId = $ck.GetAttribute("s")
          Set-CellText $cDoc $rn "K" $sr.KMap[$kv] $stId
          $kFixed++
        }
      }
    }
    if ($sr.LMap.Count -gt 0) {
      $cl = $row.SelectSingleNode("m:c[@r='L$rn']", $cNsm)
      if ($null -ne $cl) {
        $lv = Get-CellText $cl $sst
        if ($sr.LMap.ContainsKey($lv)) {
          $stId = $cl.GetAttribute("s")
          Set-CellText $cDoc $rn "L" $sr.LMap[$lv] $stId
          $lFixed++
        }
      }
    }
  }
}
Write-Output "Costs blank-row codes upgraded: K=$kFixed cells, L=$lFixed cells"

# Keep Costs Land Purchase rows 4..8 right-side canvas fill clean (A..O)
foreach ($rn in @(4, 5, 6, 7, 8)) {
  for ($ci = 4; $ci -le 15; $ci++) {
    $colL = [string][char](64 + $ci)
    $cell = $cDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='$colL$rn']", $cNsm)
    if ($null -eq $cell) {
      [void](Ensure-Cell $cDoc $rn $colL "360")
    }
  }
}

# Costs!V1 = v41
Set-CellText $cDoc 1 "V" "v41" "32"

# ==============================================================================
# PART 4: CRITICAL PATH B31 LABEL + USER GUIDE H2 + JV WATERFALL POLISH
# ==============================================================================
$cpDoc = $sheetDocs["Critical Path"]
$cpNsm = New-Object System.Xml.XmlNamespaceManager($cpDoc.NameTable)
$cpNsm.AddNamespace("m", $NS_M)
$cpB31 = $cpDoc.SelectSingleNode("//m:sheetData/m:row[@r='31']/m:c[@r='B31']", $cpNsm)
$cpB31St = if ($null -ne $cpB31) { $cpB31.GetAttribute("s") } else { "" }
Set-CellText $cpDoc 31 "B" "Construction timeframe - per sub-stage (months)" $cpB31St

$ugDoc = $sheetDocs["User Guide"]
$ugNsm = New-Object System.Xml.XmlNamespaceManager($ugDoc.NameTable)
$ugNsm.AddNamespace("m", $NS_M)
$ugH2 = $ugDoc.SelectSingleNode("//m:sheetData/m:row[@r='2']/m:c[@r='H2']", $ugNsm)
$ugH2St = if ($null -ne $ugH2) { $ugH2.GetAttribute("s") } else { "" }
Set-CellText $ugDoc 2 "H" "v41  |  xFEASO" $ugH2St

# JV Waterfall col C width -> 2.2, crisp outer frame on Section 1 (B4:H15) and Section 2 (B17:H32), footer -> v41
$jvDoc = $sheetDocs["JV Waterfall"]
$jvNsm = New-Object System.Xml.XmlNamespaceManager($jvDoc.NameTable)
$jvNsm.AddNamespace("m", $NS_M)
$jvColC = $jvDoc.SelectSingleNode("//m:cols/m:col[@min='3' and @max='3']", $jvNsm)
if ($null -ne $jvColC) { $jvColC.SetAttribute("width", "2.2"); $jvColC.SetAttribute("customWidth", "1") }

$jvFooter = $jvDoc.SelectSingleNode("//m:headerFooter/m:oddFooter", $jvNsm)
if ($null -ne $jvFooter) {
  $jvFooter.InnerText = $jvFooter.InnerText -replace 'v40', 'v41'
}

# Apply crisp left/right/bottom border frame around JV Waterfall Sections 1 (B4:H14) & 2 (B17:H31)
function Frame-Range([xml]$doc, [int]$rTop, [int]$rBot, [string]$colL, [string]$colR) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $ciL = Col-ToIdx $colL
  $ciR = Col-ToIdx $colR
  for ($rn = $rTop; $rn -le $rBot; $rn++) {
    $cL = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='$colL$rn']", $nsm)
    if ($null -ne $cL) {
      $b = [int]($cL.GetAttribute("s"))
      $cL.SetAttribute("s", [string](Get-FramedXf $b "left" "thin" "FF1B2420"))
    }
    $cR = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='$colR$rn']", $nsm)
    if ($null -ne $cR) {
      $b = [int]($cR.GetAttribute("s"))
      $cR.SetAttribute("s", [string](Get-FramedXf $b "right" "thin" "FF1B2420"))
    }
    if ($rn -eq $rBot) {
      for ($ci = $ciL; $ci -le $ciR; $ci++) {
        $cl = [string][char](64 + $ci)
        $c = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='$cl$rn']", $nsm)
        if ($null -ne $c) {
          $b = [int]($c.GetAttribute("s"))
          $c.SetAttribute("s", [string](Get-FramedXf $b "bottom" "medium" "FF1B2420"))
        }
      }
    }
  }
}
Frame-Range $jvDoc 4 14 "B" "H"
Frame-Range $jvDoc 17 31 "B" "H"

# Save styles.xml & all patched sheets
$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc
foreach ($nm in $sheetDocs.Keys) {
  Sort-WorksheetChildren $sheetDocs[$nm]
  $patchedParts[$sheetPath[$nm]] = Get-XmlBytes $sheetDocs[$nm]
}

# ==============================================================================
# PART 5: WRITE OUTPUT XLSX (BYTE-FOR-BYTE COPY OF UNMODIFIED PARTS)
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
