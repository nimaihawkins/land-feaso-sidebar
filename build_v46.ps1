param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v45.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v46.xlsx"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$ENDASH = [string][char]0x2013
$ARROW  = [string][char]0x2192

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

function Ensure-Row([xml]$doc, $nsm, [int]$rn, [string]$height = "", [string]$hidden = "") {
  $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
  $row = $sd.SelectSingleNode("m:row[@r='$rn']", $nsm)
  if ($null -eq $row) {
    $row = $doc.CreateElement("row", $NS_M)
    $row.SetAttribute("r", [string]$rn)
    $inserted = $false
    foreach ($ex in @($sd.SelectNodes("m:row", $nsm))) {
      if ([int]$ex.GetAttribute("r") -gt $rn) {
        [void]$sd.InsertBefore($row, $ex)
        $inserted = $true
        break
      }
    }
    if (-not $inserted) { [void]$sd.AppendChild($row) }
  }
  if ($height -ne "") {
    $row.SetAttribute("ht", $height)
    $row.SetAttribute("customHeight", "1")
  }
  if ($hidden -eq "1") { $row.SetAttribute("hidden", "1") }
  elseif ($hidden -eq "0") { $row.RemoveAttribute("hidden") }
  return $row
}

function Ensure-Cell([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$styleIdx = "") {
  $row = Ensure-Row $doc $nsm $rn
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

function Set-CellText([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$text, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.SetAttribute("t", "inlineStr")
  $isEl = $doc.CreateElement("is", $NS_M)
  $tEl = $doc.CreateElement("t", $NS_M)
  if ($text -match '^\s|\s$') { $tEl.SetAttribute("xml:space", "preserve") }
  $tEl.InnerText = $text
  [void]$isEl.AppendChild($tEl)
  [void]$c.AppendChild($isEl)
}

function Set-CellNum([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$numStr, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $vEl = $doc.CreateElement("v", $NS_M)
  $vEl.InnerText = $numStr
  [void]$c.AppendChild($vEl)
}

function Set-CellFormula([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$formula, [string]$styleIdx = "", [string]$tAttr = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  if ($tAttr -ne "") { $c.SetAttribute("t", $tAttr) } else { $c.RemoveAttribute("t") }
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
}

function Clear-Cell([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
}

function Upsert-DefinedName([xml]$wbDoc, $wbNsm, [string]$name, [string]$formula) {
  $dns = $wbDoc.SelectSingleNode("//m:definedNames", $wbNsm)
  $ex = $dns.SelectSingleNode("m:definedName[@name='$name' and not(@localSheetId)]", $wbNsm)
  if ($null -eq $ex) {
    $ex = $wbDoc.CreateElement("definedName", $NS_M)
    $ex.SetAttribute("name", $name)
    [void]$dns.AppendChild($ex)
  }
  $ex.InnerText = $formula
}

function Set-FooterVersion([xml]$doc, $nsm, [string]$footerText) {
  $of = $doc.SelectSingleNode("//m:headerFooter/m:oddFooter", $nsm)
  if ($null -ne $of) { $of.InnerText = $footerText }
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
$bordersEl = $stDoc.SelectSingleNode("//m:styleSheet/m:borders", $stNsm)
$fontsEl   = $stDoc.SelectSingleNode("//m:styleSheet/m:fonts", $stNsm)
$xfsEl     = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $stNsm)

function Add-CustomBorder([string]$leftS, [string]$leftRgb, [string]$rightS, [string]$rightRgb, [string]$topS, [string]$topRgb, [string]$botS, [string]$botRgb) {
  $bd = $stDoc.CreateElement("border", $NS_M)
  foreach ($side in @(
    @{ n="left";   s=$leftS;  c=$leftRgb },
    @{ n="right";  s=$rightS; c=$rightRgb },
    @{ n="top";    s=$topS;   c=$topRgb },
    @{ n="bottom"; s=$botS;   c=$botRgb }
  )) {
    $el = $stDoc.CreateElement($side.n, $NS_M)
    if ($side.s -ne "") {
      $el.SetAttribute("style", $side.s)
      if ($side.c -ne "") {
        $co = $stDoc.CreateElement("color", $NS_M)
        $co.SetAttribute("rgb", $side.c)
        [void]$el.AppendChild($co)
      }
    }
    [void]$bd.AppendChild($el)
  }
  $diag = $stDoc.CreateElement("diagonal", $NS_M)
  [void]$bd.AppendChild($diag)
  [void]$bordersEl.AppendChild($bd)
  $id = $bordersEl.SelectNodes("m:border", $stNsm).Count - 1
  $bordersEl.SetAttribute("count", [string]($id + 1))
  return $id
}

function Clone-Xf([int]$baseId, [hashtable]$attrs = @{}) {
  $xfs = $xfsEl.SelectNodes("m:xf", $stNsm)
  $nx = $xfs[$baseId].CloneNode($true)
  foreach ($k in $attrs.Keys) { $nx.SetAttribute($k, [string]$attrs[$k]) }
  if ($attrs.ContainsKey("numFmtId")) { $nx.SetAttribute("applyNumberFormat", "1") }
  if ($attrs.ContainsKey("fontId")) { $nx.SetAttribute("applyFont", "1") }
  if ($attrs.ContainsKey("fillId")) { $nx.SetAttribute("applyFill", "1") }
  if ($attrs.ContainsKey("borderId")) { $nx.SetAttribute("applyBorder", "1") }
  [void]$xfsEl.AppendChild($nx)
  $id = $xfsEl.SelectNodes("m:xf", $stNsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($id + 1))
  return [string]$id
}

function Clone-MutedFont([int]$baseFontId) {
  $fonts = $fontsEl.SelectNodes("m:font", $stNsm)
  $nf = $fonts[$baseFontId].CloneNode($true)
  foreach ($c in @($nf.SelectNodes("m:color", $stNsm))) { [void]$nf.RemoveChild($c) }
  $co = $stDoc.CreateElement("color", $NS_M); $co.SetAttribute("rgb", "FF64748B")
  [void]$nf.AppendChild($co)
  foreach ($b in @($nf.SelectNodes("m:b", $stNsm))) { [void]$nf.RemoveChild($b) }
  if ($null -eq $nf.SelectSingleNode("m:i", $stNsm)) {
    [void]$nf.AppendChild($stDoc.CreateElement("i", $NS_M))
  }
  [void]$fontsEl.AppendChild($nf)
  $id = $fontsEl.SelectNodes("m:font", $stNsm).Count - 1
  $fontsEl.SetAttribute("count", [string]($id + 1))
  return $id
}

# ==============================================================================
# 1. STYLES: Clean Costs Notes borders + Setup M5:M6 inner border + Loans clean labels
# ==============================================================================
$bdNotesHdr  = Add-CustomBorder "thin" "FFCBD5E1" "medium" "FF1F1F1F" "medium" "FF1F1F1F" "thin" "FF1F1F1F"
$bdNotesData = Add-CustomBorder "thin" "FFCBD5E1" "medium" "FF1F1F1F" "thin" "FFE2E8F0" "thin" "FFE2E8F0"
$bdNotesBot  = Add-CustomBorder "thin" "FFCBD5E1" "medium" "FF1F1F1F" "thin" "FFE2E8F0" "medium" "FF1F1F1F"
$bdThinGrid  = Add-CustomBorder "thin" "FFE2E8F0" "thin" "FFE2E8F0" "thin" "FFE2E8F0" "thin" "FFE2E8F0"

$sNotesHdr   = Clone-Xf 465 @{ borderId = $bdNotesHdr }
$sNotesData  = Clone-Xf 475 @{ borderId = $bdNotesData }
$sNotesAuto  = Clone-Xf 433 @{ borderId = $bdNotesData }
$sNotesBot   = Clone-Xf 475 @{ borderId = $bdNotesBot }
$sColRInner  = Clone-Xf 475 @{ borderId = $bdThinGrid }
$sSetupM56   = Clone-Xf 440 @{ borderId = 1 }
$fMuted      = Clone-MutedFont 6
$sLoanClean  = Clone-Xf 0 @{ fontId = $fMuted; fillId = 0; borderId = 0 }
$sLoanTitle  = Clone-Xf 522 @{ fillId = 0; borderId = 0 }
Write-Output "Created clean border & label styles (sNotesHdr=$sNotesHdr, sNotesData=$sNotesData, sNotesBot=$sNotesBot, sColRInner=$sColRInner, sSetupM56=$sSetupM56)."

# ==============================================================================
# 2. CALC: Convert rows 1930..2113 monthly formulas to compact 4-chunk shared formulas
#          with fast short-circuit IF($E{cr}=0,0,...) — shrinks workbook by ~1.1 MB!
# ==============================================================================
$calcDoc = Load-XmlFromZip $srcZip $sheetPath["Calc"]
$kNsm = New-Object System.Xml.XmlNamespaceManager($calcDoc.NameTable)
$kNsm.AddNamespace("m", $NS_M)

$chunks = @(
  @{ s=11;  e=70  },  # K..BV (60 cols)
  @{ s=71;  e=130 },  # BW..EH
  @{ s=131; e=190 },  # EI..GT
  @{ s=191; e=250 }   # GU..IP
)
$si = 4500
$sharedConverted = 0

function Rebuild-SharedRow($rowEl, [int]$rn, [string]$styleIdx, [scriptblock]$formulaBuilder) {
  # Remove existing monthly cells K..IP (col >= 11)
  $toRem = @()
  foreach ($c in $rowEl.SelectNodes("m:c", $kNsm)) {
    $colL = $c.GetAttribute("r") -replace '\d+', ''
    if ((Col-ToIdx $colL) -ge 11) { $toRem += $c }
  }
  foreach ($c in $toRem) { [void]$rowEl.RemoveChild($c) }

  foreach ($ch in $chunks) {
    $cStart = Idx-ToCol $ch.s
    $cEnd   = Idx-ToCol $ch.e
    $curSi  = $script:si
    $script:si++
    for ($ci = $ch.s; $ci -le $ch.e; $ci++) {
      $mc = Idx-ToCol $ci
      $cEl = $calcDoc.CreateElement("c", $NS_M)
      $cEl.SetAttribute("r", "$mc$rn")
      $cEl.SetAttribute("s", $styleIdx)
      $fEl = $calcDoc.CreateElement("f", $NS_M)
      $fEl.SetAttribute("t", "shared")
      $fEl.SetAttribute("si", [string]$curSi)
      if ($ci -eq $ch.s) {
        $fEl.SetAttribute("ref", "${cStart}${rn}:${cEnd}${rn}")
        $fEl.InnerText = (& $formulaBuilder $mc $rn)
      }
      [void]$cEl.AppendChild($fEl)
      [void]$rowEl.AppendChild($cEl)
    }
    $script:sharedConverted++
  }
}

$calcSd = $calcDoc.SelectSingleNode("//m:sheetData", $kNsm)
for ($cr = 1930; $cr -le 2109; $cr++) {
  $rowEl = $calcSd.SelectSingleNode("m:row[@r='$cr']", $kNsm)
  if ($null -eq $rowEl) { continue }
  Rebuild-SharedRow $rowEl $cr "116" {
    param($mc, $r)
    return 'IF($E' + $r + '=0,0,IF(AND(' + $mc + '$3>=$F' + $r + ',' + $mc + '$3<$F' + $r + '+$G' + $r + '),$E' + $r + '*IF(LEFT($H' + $r + ',1)="S",(COS(PI()*(' + $mc + '$3-$F' + $r + ')/$G' + $r + ')-COS(PI()*(' + $mc + '$3-$F' + $r + '+1)/$G' + $r + '))/2,IF(LEFT($H' + $r + ',1)="Q",IF(MOD(' + $mc + '$3-$F' + $r + ',3)=0,1/(INT(($G' + $r + '-1)/3)+1),0),IF(LEFT($H' + $r + ',1)="A",IF(MOD(' + $mc + '$3-$F' + $r + ',12)=0,1/(INT(($G' + $r + '-1)/12)+1),0),1/$G' + $r + ')))*IF(RIGHT($H' + $r + ',1)="R",' + $mc + '$1870,IF(RIGHT($H' + $r + ',1)="S",INDEX($K$1870:$IP$1870,1,MIN(240,MAX(1,$F' + $r + '))),1)),0))'
  }
}
$subRanges = @(
  @{ r=2110; s=1930; e=1989 },
  @{ r=2111; s=1990; e=2049 },
  @{ r=2112; s=2050; e=2109 }
)
foreach ($sr in $subRanges) {
  $rowEl = $calcSd.SelectSingleNode("m:row[@r='$($sr.r)']", $kNsm)
  if ($null -eq $rowEl) { continue }
  $r1 = $sr.s; $r2 = $sr.e
  Rebuild-SharedRow $rowEl $sr.r "130" {
    param($mc, $r)
    return "SUM(${mc}${r1}:${mc}${r2})"
  }
}
$totRowEl = $calcSd.SelectSingleNode("m:row[@r='2113']", $kNsm)
if ($null -ne $totRowEl) {
  Rebuild-SharedRow $totRowEl 2113 "130" {
    param($mc, $r)
    return "SUM(${mc}2110:${mc}2112)"
  }
}
Sort-WorksheetChildren $calcDoc
Write-Output "Converted Calc rows 1930..2113 to $sharedConverted compact 4-chunk shared formula groups (next si=$si)."

# ==============================================================================
# 3. SETUP: Unified Yr 1 - Yr 10 Complex Escalation Matrix (no bolted-on divider)
# ==============================================================================
$setDoc = Load-XmlFromZip $srcZip $sheetPath["Setup"]
$stNsm2 = New-Object System.Xml.XmlNamespaceManager($setDoc.NameTable)
$stNsm2.AddNamespace("m", $NS_M)

# Remove N4:Q4 merge, expand F15:M15 -> F15:Q15
$setMc = $setDoc.SelectSingleNode("//m:mergeCells", $stNsm2)
foreach ($mc in @($setMc.SelectNodes("m:mergeCell", $stNsm2))) {
  $rf = $mc.GetAttribute("ref")
  if ($rf -eq "N4:Q4") { [void]$setMc.RemoveChild($mc) }
  elseif ($rf -eq "F15:M15") { $mc.SetAttribute("ref", "F15:Q15") }
}
$setMc.SetAttribute("count", [string]$setMc.SelectNodes("m:mergeCell", $stNsm2).Count)

# Seamless dark header across N4:Q4 (empty text, outer border only on Q4)
foreach ($cl in @("N","O","P")) { Clear-Cell $setDoc $stNsm2 4 $cl "406" }
Clear-Cell $setDoc $stNsm2 4 "Q" "442"

# Strip heavy vertical divider on Col M (rows 5..15)
foreach ($rn in @(5, 6)) { $cm = Ensure-Cell $setDoc $stNsm2 $rn "M" $sSetupM56 }
[void](Ensure-Cell $setDoc $stNsm2 7 "M" "375")
[void](Ensure-Cell $setDoc $stNsm2 8 "M" "366")
foreach ($rn in 9..14) { [void](Ensure-Cell $setDoc $stNsm2 $rn "M" "382") }
[void](Ensure-Cell $setDoc $stNsm2 15 "M" "421")
foreach ($cl in @("N","O","P")) { [void](Ensure-Cell $setDoc $stNsm2 15 $cl "421") }
[void](Ensure-Cell $setDoc $stNsm2 15 "Q" "443")

# Keep Yr 7-10 columns (N:Q, min=14 max=17) permanently visible in both Simple & Complex modes
$setCols = $setDoc.SelectSingleNode("//m:cols", $stNsm2)
foreach ($colEl in $setCols.SelectNodes("m:col", $stNsm2)) {
  if ([int]$colEl.GetAttribute("min") -eq 14 -and [int]$colEl.GetAttribute("max") -eq 17) {
    $colEl.RemoveAttribute("hidden")
  }
}

Sort-WorksheetChildren $setDoc
Write-Output "Unified Setup Yr 1 - Yr 10 Complex Escalation Matrix (removed N4:Q4 header & M vertical divider)."

# ==============================================================================
# 4. COSTS: Clean outer/inner borders across Sections 1..12 + bump V1 -> v46
# ==============================================================================
$costsDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
$cNsm = New-Object System.Xml.XmlNamespaceManager($costsDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)

# Strip stray right:medium borders on Col R (Acq & Contingency)
[void](Ensure-Cell $costsDoc $cNsm 127 "R" "462")
[void](Ensure-Cell $costsDoc $cNsm 252 "R" "40")
foreach ($rn in 128..147) { [void](Ensure-Cell $costsDoc $cNsm $rn "R" $sColRInner) }
[void](Ensure-Cell $costsDoc $cNsm 253 "R" $sColRInner)
[void](Ensure-Cell $costsDoc $cNsm 254 "R" "469")
for ($p = 0; $p -lt 8; $p++) {
  $a = 150 + $p * 12
  [void](Ensure-Cell $costsDoc $cNsm ($a + 1) "R" "462")
  foreach ($rn in ($a + 2)..($a + 9)) {
    [void](Ensure-Cell $costsDoc $cNsm $rn "R" $sColRInner)
  }
}

# Clean Notes (Col W) headers & data rows across Sections 1..12
$wHdrRows = @(10, 127, 252, 259, 566, 873, 1179, 1215, 1253, 1577, 1643, 1709)
for ($p = 0; $p -lt 8; $p++) {
  $wHdrRows += (35 + $p * 11 + 2)
  $wHdrRows += (150 + $p * 12 + 1)
}
foreach ($hr in $wHdrRows) { [void](Ensure-Cell $costsDoc $cNsm $hr "W" $sNotesHdr) }

$wDataBands = @(
  @{ s=11;   e=31   },
  @{ s=128;  e=147  },
  @{ s=253;  e=253  },
  @{ s=260;  e=559  },
  @{ s=567;  e=866  },
  @{ s=874;  e=1173 },
  @{ s=1182; e=1209 },
  @{ s=1216; e=1245 },
  @{ s=1254; e=1553 },
  @{ s=1578; e=1637 },
  @{ s=1644; e=1703 },
  @{ s=1710; e=1769 }
)
for ($p = 0; $p -lt 8; $p++) {
  $b = 35 + $p * 11; $a = 150 + $p * 12
  $wDataBands += @{ s=($b+3); e=($b+8) }
  $wDataBands += @{ s=($a+2); e=($a+9) }
}
foreach ($bd in $wDataBands) {
  for ($rn = $bd.s; $rn -le $bd.e; $rn++) {
    [void](Ensure-Cell $costsDoc $cNsm $rn "W" $sNotesData)
  }
}
[void](Ensure-Cell $costsDoc $cNsm 1180 "W" $sNotesAuto)
[void](Ensure-Cell $costsDoc $cNsm 1181 "W" $sNotesAuto)
[void](Ensure-Cell $costsDoc $cNsm 254 "W" $sNotesBot)

Set-CellText $costsDoc $cNsm 1 "V" "v46"
Sort-WorksheetChildren $costsDoc
Write-Output "Cleaned Costs Col R & Col W borders across Sections 1..12 and bumped Costs!V1 -> v46."

# ==============================================================================
# 5. LOANS: Move Fin_N/Fin_Refi to AI4/AJ4, Default Rate to D9, clear B4:D6 box,
#           hide manual override block 172..416, add 8 global cost-scope flags
#           (AA4:AH4) + Loans!I119:I168 stage eligible cost base -> L14:L33
# ==============================================================================
$lnDoc = Load-XmlFromZip $srcZip $sheetPath["Loans"]
$lnNsm = New-Object System.Xml.XmlNamespaceManager($lnDoc.NameTable)
$lnNsm.AddNamespace("m", $NS_M)

# Capture current Fin_N, Fin_Refi, Default Base Rate
$cD4 = $lnDoc.SelectSingleNode("//m:c[@r='D4']/m:v", $lnNsm)
$oldFinN = if ($null -ne $cD4) { $cD4.InnerText } else { "11" }
$oldRefi = "Y"
$cD5 = $lnDoc.SelectSingleNode("//m:c[@r='D5']", $lnNsm)
if ($null -ne $cD5 -and $cD5.GetAttribute("t") -eq "inlineStr") { $oldRefi = $cD5.InnerText }
$cD6 = $lnDoc.SelectSingleNode("//m:c[@r='D6']/m:v", $lnNsm)
$oldBaseRate = if ($null -ne $cD6) { $cD6.InnerText } else { "0.0485" }

# Hidden control cells AA4:AJ4
foreach ($col in @("AA","AB","AC","AD","AE","AF","AG","AH")) {
  Set-CellText $lnDoc $lnNsm 4 $col "Y"
}
Set-CellNum  $lnDoc $lnNsm 4 "AI" $oldFinN
Set-CellText $lnDoc $lnNsm 4 "AJ" $oldRefi

# Hide cols AA..AJ if not already hidden
$lnCols = $lnDoc.SelectSingleNode("//m:cols", $lnNsm)
if ($null -eq $lnCols.SelectSingleNode("m:col[@min='27' and @max='36']", $lnNsm)) {
  $hc = $lnDoc.CreateElement("col", $NS_M)
  $hc.SetAttribute("min", "27"); $hc.SetAttribute("max", "36")
  $hc.SetAttribute("width", "8"); $hc.SetAttribute("hidden", "1"); $hc.SetAttribute("customWidth", "1")
  [void]$lnCols.AppendChild($hc)
}

# Remove merges B4:C4, B5:C5, B6:C6 and clear old box
$lnMc = $lnDoc.SelectSingleNode("//m:mergeCells", $lnNsm)
foreach ($mc in @($lnMc.SelectNodes("m:mergeCell", $lnNsm))) {
  if ($mc.GetAttribute("ref") -in @("B4:C4","B5:C5","B6:C6")) { [void]$lnMc.RemoveChild($mc) }
}
$lnMc.SetAttribute("count", [string]$lnMc.SelectNodes("m:mergeCell", $lnNsm).Count)
foreach ($rn in 4..6) {
  foreach ($cl in @("B","C","D")) { Clear-Cell $lnDoc $lnNsm $rn $cl $sLoanClean }
}
Set-CellText $lnDoc $lnNsm 4 "B" "LOAN FACILITIES" $sLoanTitle
Set-CellText $lnDoc $lnNsm 5 "B" ("Configured in Settings " + $ARROW + " Loans") $sLoanClean

# Move Default Cash Rate / BBSY cleanly onto Row 9 (D9)
Set-CellText $lnDoc $lnNsm 9 "C" "Default Cash Rate / BBSY (% p.a.)" "258"
Set-CellNum  $lnDoc $lnNsm 9 "D" $oldBaseRate "529"
Set-CellText $lnDoc $lnNsm 9 "E" ("Monthly curve " + $ARROW) $sLoanClean

# Update $D$6 -> $D$9 in Loans formulas (K9, BW9, EI9, GU9, F39)
foreach ($addr in @("K9","BW9","EI9","GU9","F39")) {
  $fEl = $lnDoc.SelectSingleNode("//m:c[@r='$addr']/m:f", $lnNsm)
  if ($null -ne $fEl) { $fEl.InnerText = $fEl.InnerText.Replace('$D$6', '$D$9') }
}

# Hide Manual Finance Costs Override block (rows 172..416) by default
for ($rn = 172; $rn -le 416; $rn++) {
  $rowEl = $lnDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $lnNsm)
  if ($null -ne $rowEl) { $rowEl.SetAttribute("hidden", "1") }
}

# Add single-column Loans!I119:I168 (loan-eligible stage dev costs — ZERO monthly formulas!)
for ($s = 1; $s -le 50; $s++) {
  $rn = 118 + $s
  $cr = 1810 + $s
  $fElig = 'IF(Loan_IncProf="Y",SUMIF(Calc!$D$132:$D$431,' + $s + ',Calc!$I$132:$I$431)+SUMIF(Calc!$A$132:$A$431,' + $s + ',Calc!$I$132:$I$431),0)' +
           '+IF(Loan_IncCiv="Y",SUMIF(Calc!$D$432:$D$731,' + $s + ',Calc!$I$432:$I$731)+SUMIF(Calc!$A$432:$A$731,' + $s + ',Calc!$I$432:$I$731),0)' +
           '+IF(Loan_IncCont="Y",N(Calc!$E$' + $cr + '),0)' +
           '+IF(Loan_IncStat="Y",SUMIF(Calc!$D$732:$D$1031,' + $s + ',Calc!$I$732:$I$1031)+SUMIF(Calc!$A$732:$A$1031,' + $s + ',Calc!$I$732:$I$1031),0)' +
           '+IF(Loan_IncMkt="Y",SUMIF(Calc!$D$1032:$D$1061,' + $s + ',Calc!$I$1032:$I$1061)+SUMIF(Calc!$A$1032:$A$1061,' + $s + ',Calc!$I$1032:$I$1061),0)' +
           '+IF(Loan_IncHold="Y",SUMIF(Calc!$D$1062:$D$1091,' + $s + ',Calc!$I$1062:$I$1091)+SUMIF(Calc!$A$1062:$A$1091,' + $s + ',Calc!$I$1062:$I$1091),0)' +
           '+IF(Loan_IncBond="Y",SUMIF(Calc!$D$1315:$D$1614,' + $s + ',Calc!$I$1315:$I$1614)+SUMIF(Calc!$A$1315:$A$1614,' + $s + ',Calc!$I$1315:$I$1614),0)' +
           '+IF(Loan_IncCust="Y",SUMIF(Calc!$D$1930:$D$2109,' + $s + ',Calc!$I$1930:$I$2109)+SUMIF(Calc!$A$1930:$A$2109,' + $s + ',Calc!$I$1930:$I$2109),0)'
  Set-CellFormula $lnDoc $lnNsm $rn "I" $fElig "261"
}
Set-CellText $lnDoc $lnNsm 118 "I" "Loan-Eligible Costs"

# Update Loans!L14:L33 (Dev Costs in Scope) to reference $I$119:$I$168 & Loan_Inc* flags
for ($rn = 14; $rn -le 33; $rn++) {
  $fL = 'IF(IQ' + $rn + '="","",IF(IQ' + $rn + '="S",INDEX($I$119:$I$168,IR' + $rn + '),IF(IQ' + $rn + '="W",IF(Loan_IncProf="Y",Calc!$I$1093,0)+IF(Loan_IncCiv="Y",Calc!$I$1094,0)+IF(Loan_IncCont="Y",Calc!$I$1095,0)+IF(Loan_IncStat="Y",Calc!$I$1096,0)+IF(Loan_IncMkt="Y",Calc!$I$1097,0)+IF(Loan_IncHold="Y",Calc!$I$1098,0)+IF(Loan_IncBond="Y",Calc!$I$1616,0)+IF(Loan_IncCust="Y",Calc!$I$2113,0)+Calc!$I$129+Funding!$I$35,0)))'
  Set-CellFormula $lnDoc $lnNsm $rn "L" $fL
}
Set-FooterVersion $lnDoc $lnNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $lnDoc
Write-Output "Cleaned Loans tab (Fin_N->AI4, Fin_Refi->AJ4, BaseRate->D9, override hidden, 8 cost-scope flags AA4:AH4, I119:I168)."

# ==============================================================================
# 6. FOOTERS, USER GUIDE & WORKBOOK DEFINED NAMES + HIDE JV WATERFALL
# ==============================================================================
$sumDoc  = Load-XmlFromZip $srcZip $sheetPath["Summary"]
$sumNsm  = New-Object System.Xml.XmlNamespaceManager($sumDoc.NameTable); $sumNsm.AddNamespace("m", $NS_M)
Set-FooterVersion $sumDoc $sumNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $sumDoc

$chDoc   = Load-XmlFromZip $srcZip $sheetPath["Chart"]
$chNsm   = New-Object System.Xml.XmlNamespaceManager($chDoc.NameTable); $chNsm.AddNamespace("m", $NS_M)
Set-FooterVersion $chDoc $chNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $chDoc

$ssDoc   = Load-XmlFromZip $srcZip $sheetPath["Stage Summary"]
$ssNsm   = New-Object System.Xml.XmlNamespaceManager($ssDoc.NameTable); $ssNsm.AddNamespace("m", $NS_M)
Set-FooterVersion $ssDoc $ssNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $ssDoc

$sensDoc = Load-XmlFromZip $srcZip $sheetPath["Sensitivity"]
$snNsm   = New-Object System.Xml.XmlNamespaceManager($sensDoc.NameTable); $snNsm.AddNamespace("m", $NS_M)
Set-FooterVersion $sensDoc $snNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $sensDoc

$crDoc   = Load-XmlFromZip $srcZip $sheetPath["Cost Report"]
$crNsm   = New-Object System.Xml.XmlNamespaceManager($crDoc.NameTable); $crNsm.AddNamespace("m", $NS_M)
Set-FooterVersion $crDoc $crNsm "&L&8xFEASO v46  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $crDoc

$ugDoc   = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
$ugNsm   = New-Object System.Xml.XmlNamespaceManager($ugDoc.NameTable); $ugNsm.AddNamespace("m", $NS_M)
Set-CellText $ugDoc $ugNsm 2 "H" "v46  |  xFEASO"
Sort-WorksheetChildren $ugDoc

# Workbook defined names
Upsert-DefinedName $wbDoc $wbNsm "Fin_N"        'Loans!$AI$4'
Upsert-DefinedName $wbDoc $wbNsm "Fin_Refi"     'Loans!$AJ$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncProf" 'Loans!$AA$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncCiv"  'Loans!$AB$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncCont" 'Loans!$AC$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncStat" 'Loans!$AD$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncMkt"  'Loans!$AE$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncHold" 'Loans!$AF$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncBond" 'Loans!$AG$4'
Upsert-DefinedName $wbDoc $wbNsm "Loan_IncCust" 'Loans!$AH$4'

# Hide JV Waterfall tab by default (toggled on in Settings -> Model & Modules)
$jvSheetTag = $wbDoc.SelectSingleNode("//m:sheets/m:sheet[@name='JV Waterfall']", $wbNsm)
if ($null -ne $jvSheetTag) { $jvSheetTag.SetAttribute("state", "hidden") }

# ==============================================================================
# 7. WRITE OUTPUT ZIP
# ==============================================================================
$overrides = @{}
$overrides["xl/workbook.xml"]           = Get-XmlBytes $wbDoc
$overrides["xl/styles.xml"]             = Get-XmlBytes $stDoc
$overrides[$sheetPath["Calc"]]          = Get-XmlBytes $calcDoc
$overrides[$sheetPath["Setup"]]         = Get-XmlBytes $setDoc
$overrides[$sheetPath["Costs"]]         = Get-XmlBytes $costsDoc
$overrides[$sheetPath["Loans"]]         = Get-XmlBytes $lnDoc
$overrides[$sheetPath["Summary"]]       = Get-XmlBytes $sumDoc
$overrides[$sheetPath["Chart"]]         = Get-XmlBytes $chDoc
$overrides[$sheetPath["Stage Summary"]] = Get-XmlBytes $ssDoc
$overrides[$sheetPath["Sensitivity"]]   = Get-XmlBytes $sensDoc
$overrides[$sheetPath["Cost Report"]]   = Get-XmlBytes $crDoc
$overrides[$sheetPath["User Guide"]]    = Get-XmlBytes $ugDoc

if (Test-Path $OutPath) { Remove-Item -Force $OutPath }
$outFs = New-Object System.IO.FileStream($OutPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$outZip = New-Object System.IO.Compression.ZipArchive($outFs, [System.IO.Compression.ZipArchiveMode]::Create)
foreach ($entry in $srcZip.Entries) {
  $newEntry = $outZip.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
  $dst = $newEntry.Open()
  if ($overrides.ContainsKey($entry.FullName)) {
    $bytes = $overrides[$entry.FullName]
    $dst.Write($bytes, 0, $bytes.Length)
  } else {
    $src = $entry.Open()
    $src.CopyTo($dst)
    $src.Close()
  }
  $dst.Close()
}
$outZip.Dispose(); $outFs.Dispose()
$srcZip.Dispose(); $inFs.Dispose()

$szIn = (Get-Item $InPath).Length
$szOut = (Get-Item $OutPath).Length
Write-Output ("Built " + $OutPath + " (" + $szOut + " bytes vs v45 " + $szIn + " bytes, delta=" + ($szOut - $szIn) + " bytes, patched " + $overrides.Count + " XML parts)")
