param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v43.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v44.xlsx"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$ENDASH = [string][char]0x2013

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

function Set-CellEmpty([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
}

function Set-CellFormula([xml]$doc, $nsm, [int]$rn, [string]$colL, [string]$formula, [string]$styleIdx = "", [string]$tAttr = "") {
  $c = Ensure-Cell $doc $nsm $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  if ($tAttr -ne "") { $c.SetAttribute("t", $tAttr) } else { $c.RemoveAttribute("t") }
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
}

function Clear-Cell([xml]$doc, $nsm, [int]$rn, [string]$colL) {
  $c = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='$colL$rn']", $nsm)
  if ($null -ne $c) {
    while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
    $c.RemoveAttribute("t")
  }
}

function Add-DV([xml]$doc, $nsm, [string]$type, [string]$sqref, [string]$formula1, [string]$allowBlank = "1") {
  $dvs = $doc.SelectSingleNode("//m:dataValidations", $nsm)
  if ($null -eq $dvs) {
    $dvs = $doc.CreateElement("dataValidations", $NS_M)
    [void]$doc.DocumentElement.AppendChild($dvs)
  }
  $dv = $doc.CreateElement("dataValidation", $NS_M)
  $dv.SetAttribute("type", $type)
  $dv.SetAttribute("allowBlank", $allowBlank)
  $dv.SetAttribute("showErrorMessage", "1")
  $dv.SetAttribute("sqref", $sqref)
  $f1 = $doc.CreateElement("formula1", $NS_M)
  $f1.InnerText = $formula1
  [void]$dv.AppendChild($f1)
  [void]$dvs.AppendChild($dv)
  $dvs.SetAttribute("count", [string]$dvs.SelectNodes("m:dataValidation", $nsm).Count)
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

function Swap-RefCol([string]$ref, [string]$colA, [string]$colB) {
  $parts = $ref -split ":"
  $out = @()
  foreach ($p in $parts) {
    if ($p -match '^([A-Z]+)(\d+)$') {
      $cl = $Matches[1]; $rn = $Matches[2]
      if ($cl -eq $colA) { $cl = $colB } elseif ($cl -eq $colB) { $cl = $colA }
      $out += "$cl$rn"
    } else { $out += $p }
  }
  return ($out -join ":")
}

function Swap-RowCells([xml]$doc, $nsm, [int]$rn, [string]$colA, [string]$colB) {
  $row = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
  if ($null -eq $row) { return }
  $cA = $row.SelectSingleNode("m:c[@r='$colA$rn']", $nsm)
  $cB = $row.SelectSingleNode("m:c[@r='$colB$rn']", $nsm)
  if ($null -eq $cA -and $null -eq $cB) { return }
  if ($null -ne $cA) {
    $cA.SetAttribute("r", "$colB$rn")
    $fA = $cA.SelectSingleNode("m:f", $nsm)
    if ($null -ne $fA -and $fA.HasAttribute("ref")) {
      $fA.SetAttribute("ref", (Swap-RefCol $fA.GetAttribute("ref") $colA $colB))
    }
  }
  if ($null -ne $cB) {
    $cB.SetAttribute("r", "$colA$rn")
    $fB = $cB.SelectSingleNode("m:f", $nsm)
    if ($null -ne $fB -and $fB.HasAttribute("ref")) {
      $fB.SetAttribute("ref", (Swap-RefCol $fB.GetAttribute("ref") $colA $colB))
    }
  }
  # Re-order cells inside row by column index
  $cells = @($row.SelectNodes("m:c", $nsm))
  $sorted = $cells | Sort-Object { Col-ToIdx ($_.GetAttribute("r") -replace '\d+', '') }
  foreach ($ce in $sorted) { [void]$row.AppendChild($ce) }
}

function Move-Cell([xml]$doc, $nsm, [int]$rn, [string]$fromCol, [string]$toCol) {
  $row = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
  if ($null -eq $row) { return }
  $cF = $row.SelectSingleNode("m:c[@r='$fromCol$rn']", $nsm)
  if ($null -eq $cF) { return }
  $cOld = $row.SelectSingleNode("m:c[@r='$toCol$rn']", $nsm)
  if ($null -ne $cOld) { [void]$row.RemoveChild($cOld) }
  $cF.SetAttribute("r", "$toCol$rn")
  $fEl = $cF.SelectSingleNode("m:f", $nsm)
  if ($null -ne $fEl -and $fEl.HasAttribute("ref")) {
    $oldRef = $fEl.GetAttribute("ref")
    $fEl.SetAttribute("ref", ($oldRef -replace "\b$fromCol(\d+)", "$toCol`$1"))
  }
  # Place in column order
  $tIdx = Col-ToIdx $toCol
  $inserted = $false
  foreach ($ex in @($row.SelectNodes("m:c", $nsm))) {
    if ($ex -eq $cF) { continue }
    $er = $ex.GetAttribute("r") -replace '\d+', ''
    if ((Col-ToIdx $er) -gt $tIdx) {
      [void]$row.InsertBefore($cF, $ex)
      $inserted = $true
      break
    }
  }
  if (-not $inserted) { [void]$row.AppendChild($cF) }
}

function Replace-CostColRefs([string]$formula) {
  $f = [regex]::Replace($formula, 'Costs!(\$?)B(\$?\d+):(\$?)B(\$?\d+)', 'Costs!${1}C${2}:${3}C${4}')
  $f = [regex]::Replace($f, 'Costs!(\$?)B(\$?\d+)', 'Costs!${1}C${2}')
  $f = [regex]::Replace($f, 'Costs!(\$?)W(\$?\d+):(\$?)W(\$?\d+)', 'Costs!${1}AK${2}:${3}AK${4}')
  $f = [regex]::Replace($f, 'Costs!(\$?)W(\$?\d+)', 'Costs!${1}AK${2}')
  return $f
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
$xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $stNsm)

function Clone-Xf([int]$baseId, [hashtable]$attrs = @{}, [string]$locked = "") {
  $xfs = $xfsEl.SelectNodes("m:xf", $stNsm)
  $nx = $xfs[$baseId].CloneNode($true)
  foreach ($k in $attrs.Keys) { $nx.SetAttribute($k, [string]$attrs[$k]) }
  if ($attrs.ContainsKey("numFmtId")) { $nx.SetAttribute("applyNumberFormat", "1") }
  if ($attrs.ContainsKey("fontId")) { $nx.SetAttribute("applyFont", "1") }
  if ($attrs.ContainsKey("fillId")) { $nx.SetAttribute("applyFill", "1") }
  if ($attrs.ContainsKey("borderId")) { $nx.SetAttribute("applyBorder", "1") }
  if ($locked -ne "") {
    $nx.SetAttribute("applyProtection", "1")
    $pr = $nx.SelectSingleNode("m:protection", $stNsm)
    if ($null -eq $pr) {
      $pr = $stDoc.CreateElement("protection", $NS_M)
      [void]$nx.AppendChild($pr)
    }
    $pr.SetAttribute("locked", $locked)
  }
  [void]$xfsEl.AppendChild($nx)
  $id = $xfsEl.SelectNodes("m:xf", $stNsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($id + 1))
  return [string]$id
}

# ==============================================================================
# 1. STYLES: Loans 20-colour spectrum + Cashflow Stage Breakdown dash formats
# ==============================================================================
$loanPalette = @(
  "FF1E3A8A","FF15803D","FFB45309","FF7C3AED","FF0F766E",
  "FFBE123C","FF0369A1","FFC2410C","FF6D28D9","FF4D7C0F",
  "FF9D174D","FF1D4ED8","FFA16207","FF0E7490","FF991B1B",
  "FF334155","FF047857","FF86198F","FF9A3412","FF3730A3"
)
$fillNodes = $fillsEl.SelectNodes("m:fill", $stNsm)
for ($i = 0; $i -lt 20; $i++) {
  $fg = $fillNodes[42 + $i].SelectSingleNode("m:patternFill/m:fgColor", $stNsm)
  if ($null -ne $fg) { $fg.SetAttribute("rgb", $loanPalette[$i]) }
}
Write-Output "Updated Loans 20-colour spectrum (fillId 42..61)."

$bordersEl = $stDoc.SelectSingleNode("//m:styleSheet/m:borders", $stNsm)
function Add-Border([int]$baseBdId, [string]$leftStyle = "", [string]$leftRgb = "") {
  $bds = $bordersEl.SelectNodes("m:border", $stNsm)
  $nb = $bds[$baseBdId].CloneNode($true)
  if ($leftStyle -ne "") {
    $lf = $nb.SelectSingleNode("m:left", $stNsm)
    if ($null -eq $lf) { $lf = $stDoc.CreateElement("left", $NS_M); [void]$nb.PrependChild($lf) }
    while ($lf.HasChildNodes) { [void]$lf.RemoveChild($lf.FirstChild) }
    if ($leftStyle -eq "none") { $lf.RemoveAttribute("style") }
    else {
      $lf.SetAttribute("style", $leftStyle)
      if ($leftRgb -ne "") {
        $co = $stDoc.CreateElement("color", $NS_M)
        $co.SetAttribute("rgb", $leftRgb)
        [void]$lf.AppendChild($co)
      }
    }
  }
  [void]$bordersEl.AppendChild($nb)
  $id = $bordersEl.SelectNodes("m:border", $stNsm).Count - 1
  $bordersEl.SetAttribute("count", [string]($id + 1))
  return $id
}
$bdGlInner = Add-Border 37 "thin" "FFE2E8F0"
$sGlInner  = Clone-Xf 466 @{ borderId = $bdGlInner }
$sStgLeft  = Clone-Xf 106 @{ borderId = 37 }
$sContGlIn = Clone-Xf 487 @{ borderId = 0 }
$sContStgL = Clone-Xf 143 @{ borderId = 38 }
$costsBorderSwapToC = @{ "461" = "462"; "485" = "40"; "466" = $sGlInner; "487" = $sContGlIn }
$costsBorderSwapToB = @{ "462" = "461"; "40" = "485"; "106" = $sStgLeft; "143" = $sContStgL }

$sCfStgNum = Clone-Xf 636 @{ numFmtId = 177 }
$sCfStgNet = Clone-Xf 637 @{ numFmtId = 177 }
Write-Output "Cloned Cashflow Stage Breakdown dash styles: sCfStgNum=$sCfStgNum, sCfStgNet=$sCfStgNet"

# ==============================================================================
# 2. LISTS: Stage dropdown with Global for Custom Sections (AM4:AM54)
# ==============================================================================
$listsDoc = Load-XmlFromZip $srcZip $sheetPath["Lists"]
$listsNsm = New-Object System.Xml.XmlNamespaceManager($listsDoc.NameTable)
$listsNsm.AddNamespace("m", $NS_M)
$existingAM = @($listsDoc.SelectNodes("//m:sheetData/m:row/m:c", $listsNsm) | Where-Object { ($_.GetAttribute("r") -replace '\d+', '') -eq "AM" })
if ($existingAM.Count -gt 0) { throw "Lists col AM is not empty ($($existingAM.Count) cells)" }
Set-CellText $listsDoc $listsNsm 3 "AM" "Custom Section Stage"
Set-CellText $listsDoc $listsNsm 4 "AM" "Global"
for ($i = 0; $i -lt 50; $i++) {
  Set-CellFormula $listsDoc $listsNsm (5 + $i) "AM" ("AC" + (4 + $i)) "" "str"
}
Sort-WorksheetChildren $listsDoc
Write-Output "Added Lists!AM4:AM54 (L_CustStage)."

# ==============================================================================
# 3. SUMMARY: Fix D7 trailing pipe + wire hidden Row 29 for Custom Sections
# ==============================================================================
$sumDoc = Load-XmlFromZip $srcZip $sheetPath["Summary"]
$sumNsm = New-Object System.Xml.XmlNamespaceManager($sumDoc.NameTable)
$sumNsm.AddNamespace("m", $NS_M)
Set-CellFormula $sumDoc $sumNsm 7 "D" 'IF(AND(In_ProjNo="",In_Ref="",In_Loc=""),"",IF(In_ProjNo="","",In_ProjNo&IF(AND(In_Ref="",In_Loc=""),"","   |   "))&IF(In_Ref="",In_Loc,IF(In_Loc="",In_Ref,In_Ref&"   |   "&In_Loc)))'
[void](Ensure-Row $sumDoc $sumNsm 29 "" "1")
Set-CellFormula $sumDoc $sumNsm 29 "D" 'IF(Cust_ActiveCnt=1,IF(Sel_CUST1>0,In_CustName1,IF(Sel_CUST2>0,In_CustName2,In_CustName3)),"Custom Cost Sections")' "10" "str"
Set-CellFormula $sumDoc $sumNsm 29 "H" 'Calc!I2053' "116"
Set-CellFormula $sumDoc $sumNsm 29 "I" 'IF(Rev_TotLots=0,0,H29/Rev_TotLots)' "116"
Set-CellFormula $sumDoc $sumNsm 29 "J" 'IF(In_Site=0,0,H29/In_Site)' "116"
Set-CellFormula $sumDoc $sumNsm 29 "K" 'IF(H38=0,0,H29/H38)' "19"
Sort-WorksheetChildren $sumDoc
Write-Output "Updated Summary!D7 and hidden Summary Row 29 for Custom Sections."

# ==============================================================================
# 4. CASHFLOW: Stage Breakdown dashes (rows 458..706) + hidden Custom rows 141..143
# ==============================================================================
$cfDoc = Load-XmlFromZip $srcZip $sheetPath["Cashflow"]
$cfNsm = New-Object System.Xml.XmlNamespaceManager($cfDoc.NameTable)
$cfNsm.AddNamespace("m", $NS_M)
$cfDashCount = 0
for ($rn = 458; $rn -le 706; $rn++) {
  $rowEl = $cfDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $cfNsm)
  if ($null -eq $rowEl) { continue }
  foreach ($c in $rowEl.SelectNodes("m:c[@s='636' or @s='637']", $cfNsm)) {
    if ($c.GetAttribute("s") -eq "636") { $c.SetAttribute("s", $sCfStgNum); $cfDashCount++ }
    elseif ($c.GetAttribute("s") -eq "637") { $c.SetAttribute("s", $sCfStgNet); $cfDashCount++ }
  }
}
Write-Output "Switched $cfDashCount Cashflow Stage Breakdown cells to dash format (numFmtId=177)."

$custCalcStarts = @(1930, 1970, 2010)
$custSubRows    = @(2050, 2051, 2052)
for ($k = 0; $k -lt 3; $k++) {
  $cfRow = 141 + $k
  $c1 = $custCalcStarts[$k]
  $c2 = $c1 + 39
  $subR = $custSubRows[$k]
  [void](Ensure-Row $cfDoc $cfNsm $cfRow "" "1")
  Set-CellFormula $cfDoc $cfNsm $cfRow "C" ("In_CustName" + ($k + 1)) "10" "str"
  Set-CellFormula $cfDoc $cfNsm $cfRow "I" ("SUM(K${cfRow}:IP${cfRow})") "139"
  for ($ci = 11; $ci -le 250; $ci++) {
    $col = Idx-ToCol $ci
    Set-CellFormula $cfDoc $cfNsm $cfRow $col ("IF(CF_StgIdx=-99,-Calc!${col}${subR},-SUMIF(Calc!`$D`$${c1}:`$D`$${c2},CF_StgIdx,Calc!${col}`$${c1}:${col}`$${c2}))") "140"
  }
}
# Update Cashflow Row 145 (TOTAL COSTS) across K..IP to include K141:K143
for ($ci = 11; $ci -le 250; $ci++) {
  $col = Idx-ToCol $ci
  Set-CellFormula $cfDoc $cfNsm 145 $col ("SUM(${col}14:${col}24)+SUM(${col}141:${col}143)") "139"
}
Sort-WorksheetChildren $cfDoc
Write-Output "Wired hidden Cashflow rows 141..143 and updated Row 145 TOTAL COSTS."

# ==============================================================================
# 5. COSTS: Swap B<->C, move W->AK, widen & unify Notes in W, add Custom 10..12
# ==============================================================================
$costsDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
$cNsm = New-Object System.Xml.XmlNamespaceManager($costsDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)

# 5a. Swap B <-> C on table header & data rows ONLY (never control cells!)
$swapRows = New-Object System.Collections.Generic.List[int]
foreach ($rn in 10..31) { $swapRows.Add($rn) }
for ($p = 0; $p -lt 8; $p++) {
  $b = 35 + $p * 11
  foreach ($rn in ($b + 2)..($b + 8)) { $swapRows.Add($rn) }
}
foreach ($rn in 127..147) { $swapRows.Add($rn) }
for ($p = 0; $p -lt 8; $p++) {
  $a = 150 + $p * 12
  foreach ($rn in ($a + 1)..($a + 9)) { $swapRows.Add($rn) }
}
foreach ($rn in 252..254) { $swapRows.Add($rn) }
foreach ($rn in 259..559) { $swapRows.Add($rn) }
foreach ($rn in 566..866) { $swapRows.Add($rn) }
foreach ($rn in 873..1173) { $swapRows.Add($rn) }
foreach ($rn in 1179..1209) { $swapRows.Add($rn) }
foreach ($rn in 1215..1245) { $swapRows.Add($rn) }
foreach ($rn in 1253..1553) { $swapRows.Add($rn) }

foreach ($rn in $swapRows) {
  Swap-RowCells $costsDoc $cNsm $rn "B" "C"
  $rowEl = $costsDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $cNsm)
  if ($null -ne $rowEl) {
    $nb = $rowEl.SelectSingleNode("m:c[@r='B$rn']", $cNsm)
    if ($null -ne $nb -and $costsBorderSwapToB.ContainsKey($nb.GetAttribute("s"))) { $nb.SetAttribute("s", $costsBorderSwapToB[$nb.GetAttribute("s")]) }
    $nc = $rowEl.SelectSingleNode("m:c[@r='C$rn']", $cNsm)
    if ($null -ne $nc -and $costsBorderSwapToC.ContainsKey($nc.GetAttribute("s"))) { $nc.SetAttribute("s", $costsBorderSwapToC[$nc.GetAttribute("s")]) }
  }
}
Write-Output ("Swapped Col B (Stage) <-> Col C (GL Code) on " + $swapRows.Count + " rows.")

# 5b. Update Costs!S column formulas (B{n} -> C{n})
$sUpdated = 0
foreach ($f in $costsDoc.SelectNodes("//m:sheetData/m:row/m:c/m:f", $cNsm)) {
  $addr = $f.ParentNode.GetAttribute("r")
  if (($addr -replace '\d+', '') -eq "S" -and $f.InnerText -ne "") {
    $newTxt = [regex]::Replace($f.InnerText, '\bB(\d+)\b', 'C$1')
    if ($newTxt -ne $f.InnerText) { $f.InnerText = $newTxt; $sUpdated++ }
  }
}
Write-Output "Updated $sUpdated Costs!S formula masters to read GL from Col C."

# 5c. Move hidden W helper formulas -> AK (col 37) on Land Purchase, Complex Land, Simple Acq, Complex Acq
$akRows = New-Object System.Collections.Generic.List[int]
foreach ($rn in 11..32) { $akRows.Add($rn) }
for ($p = 0; $p -lt 8; $p++) {
  $b = 35 + $p * 11
  foreach ($rn in ($b + 3)..($b + 9)) { $akRows.Add($rn) }
}
foreach ($rn in 128..147) { $akRows.Add($rn) }
for ($p = 0; $p -lt 8; $p++) {
  $a = 150 + $p * 12
  foreach ($rn in ($a + 2)..($a + 9)) { $akRows.Add($rn) }
}
foreach ($rn in $akRows) { Move-Cell $costsDoc $cNsm $rn "W" "AK" }
# Update SUM(W...) -> SUM(AK...) on AK32 & Complex Land total rows (b+9)
foreach ($rn in (@(32) + @(0..7 | ForEach-Object { 35 + $_ * 11 + 9 }))) {
  $cAk = $costsDoc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']/m:c[@r='AK$rn']/m:f", $cNsm)
  if ($null -ne $cAk -and $cAk.InnerText -match 'W') {
    $cAk.InnerText = [regex]::Replace($cAk.InnerText, '\bW(\d+)', 'AK$1')
  }
}
# Update col widths: widen W (23) -> 52, add hidden col AK (37)
$colsEl = $costsDoc.SelectSingleNode("//m:cols", $cNsm)
foreach ($colEl in $colsEl.SelectNodes("m:col", $cNsm)) {
  if ([int]$colEl.GetAttribute("min") -eq 23 -and [int]$colEl.GetAttribute("max") -eq 23) {
    $colEl.SetAttribute("width", "52")
    $colEl.SetAttribute("customWidth", "1")
  }
}
if ($null -eq $colsEl.SelectSingleNode("m:col[@min='37']", $cNsm)) {
  $akCol = $costsDoc.CreateElement("col", $NS_M)
  $akCol.SetAttribute("min", "37")
  $akCol.SetAttribute("max", "37")
  $akCol.SetAttribute("width", "14")
  $akCol.SetAttribute("hidden", "1")
  $akCol.SetAttribute("customWidth", "1")
  [void]$colsEl.AppendChild($akCol)
}
Write-Output ("Moved " + $akRows.Count + " hidden Costs!W helper cells -> AK and widened W to 52.")

# 5d. Unified editable Notes in Col W on Sections 1, 2, 3 (clear old Notes in R127..147, Complex Acq R, R252..254)
Set-CellText $costsDoc $cNsm 10 "W" "Notes" "465"
foreach ($rn in 11..31) { Set-CellEmpty $costsDoc $cNsm $rn "W" "475" }
for ($p = 0; $p -lt 8; $p++) {
  $b = 35 + $p * 11
  Set-CellText $costsDoc $cNsm ($b + 2) "W" "Notes" "465"
  foreach ($rn in ($b + 3)..($b + 8)) { Set-CellEmpty $costsDoc $cNsm $rn "W" "475" }
}
Set-CellText $costsDoc $cNsm 127 "W" "Notes" "465"
Clear-Cell $costsDoc $cNsm 127 "R"
foreach ($rn in 128..147) {
  Set-CellEmpty $costsDoc $cNsm $rn "W" "475"
  Clear-Cell $costsDoc $cNsm $rn "R"
}
for ($p = 0; $p -lt 8; $p++) {
  $a = 150 + $p * 12
  Set-CellText $costsDoc $cNsm ($a + 1) "W" "Notes" "465"
  Clear-Cell $costsDoc $cNsm ($a + 1) "R"
  foreach ($rn in ($a + 2)..($a + 9)) {
    Set-CellEmpty $costsDoc $cNsm $rn "W" "475"
    Clear-Cell $costsDoc $cNsm $rn "R"
  }
}
Set-CellText $costsDoc $cNsm 252 "W" "Notes" "486"
Clear-Cell $costsDoc $cNsm 252 "R"
foreach ($rn in 253..254) {
  Set-CellEmpty $costsDoc $cNsm $rn "W" "475"
  Clear-Cell $costsDoc $cNsm $rn "R"
}
# Update Costs CF sqref B130:R147 -> B130:Q147 W130:W147
foreach ($cfNode in $costsDoc.SelectNodes("//m:conditionalFormatting", $cNsm)) {
  if ($cfNode.GetAttribute("sqref") -eq "B130:R147") {
    $cfNode.SetAttribute("sqref", "B130:Q147 W130:W147")
  }
}

# 5e. Build 3 pre-wired hidden-by-default Custom Cost Sections (10, 11, 12) at rows 1574..1708
$c1554H = $costsDoc.SelectSingleNode("//m:c[@r='H1554']", $cNsm)
$sTotCurr = if ($c1554H -and $c1554H.HasAttribute("s")) { $c1554H.GetAttribute("s") } else { "483" }
$c1554B = $costsDoc.SelectSingleNode("//m:c[@r='B1554']", $cNsm)
$sTotLbl = if ($c1554B -and $c1554B.HasAttribute("s")) { $c1554B.GetAttribute("s") } else { "483" }
$c260 = @{}
foreach ($col in @("B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R","S","T","U","V","W")) {
  $nd = $costsDoc.SelectSingleNode("//m:c[@r='${col}260']", $cNsm)
  $c260[$col] = if ($nd -and $nd.HasAttribute("s")) { $nd.GetAttribute("s") } else { "" }
}
$c259 = @{}
foreach ($col in @("B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R","W")) {
  $nd = $costsDoc.SelectSingleNode("//m:c[@r='${col}259']", $cNsm)
  $c259[$col] = if ($nd -and $nd.HasAttribute("s")) { $nd.GetAttribute("s") } else { "" }
}

$custBases = @(1574, 1619, 1664)
$custGLSqrefs = @()
$custStgSqrefs = @()
$custQtySqrefs = @()
$custSprSqrefs = @()
$custEscSqrefs = @()
$custYnSqrefs = @()
$custFundSqrefs = @()
$custBasisSqrefs = @()

for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $secNum = 10 + $k
  $base = $custBases[$k]
  $ctrlR = $base + 1
  $hdrR = $base + 2
  $r1 = $base + 3
  $r40 = $base + 42
  $totR = $base + 43
  $calcStart = $custCalcStarts[$k]

  # Banner row
  [void](Ensure-Row $costsDoc $cNsm $base "20" "1")
  Set-CellFormula $costsDoc $cNsm $base "B" ('"' + $secNum + '. "&UPPER(D' + $base + ')') "707" "str"
  foreach ($fc in @("C","E","F")) { Set-CellEmpty $costsDoc $cNsm $base $fc "707" }
  Set-CellText $costsDoc $cNsm $base "D" ("Custom Section " + $kn) "707"
  Set-CellText $costsDoc $cNsm $base "G" "Ex GST" "705"
  $custBasisSqrefs += "G$base"
  if ($k -eq 0) {
    Set-CellFormula $costsDoc $cNsm $base "Y" 'IF(Sel_CUST1>0,1,0)+IF(Sel_CUST2>0,1,0)+IF(Sel_CUST3>0,1,0)'
  }
  Set-CellFormula $costsDoc $cNsm $base "V" ('IF(C' + $ctrlR + '>0,"Show","Hide")') "" "str"

  # Selector row
  [void](Ensure-Row $costsDoc $cNsm $ctrlR "18" "1")
  Set-CellText $costsDoc $cNsm $ctrlR "B" "No. of rows (0-40)" "483"
  Set-CellNum $costsDoc $cNsm $ctrlR "C" "0" "44"
  Set-CellFormula $costsDoc $cNsm $ctrlR "F" ('"Rows used: "&C' + $ctrlR + '&" of 40 (tag Global or Stage 1-50 in Col B)"') "483" "str"
  Set-CellText $costsDoc $cNsm $ctrlR "V" "Hide"

  # Header row (Stage in B, GL in C, Notes in W)
  [void](Ensure-Row $costsDoc $cNsm $hdrR "28" "1")
  $hdrMap = @{
    B="Stage"; C="GL code"; D="Description"; E="Qty Basis"; F="Qty"; G="Unit Rate ($)";
    H="Total ($ exc GST)"; I="Start month"; J="Span (months)"; K="Spread (M/Q/A/S)";
    L="Escalate (N/S/R)"; M="GST (Y/N)"; N="Cashflow period"; O="Escalated total ($)";
    P="Cost to date ($)"; Q="Remaining ($)"; R="Funding Stage"; W="Notes"
  }
  foreach ($col in $hdrMap.Keys) {
    $hst = if ($col -eq "B") { "461" } elseif ($col -eq "C") { "462" } else { $c259[$col] }
    Set-CellText $costsDoc $cNsm $hdrR $col $hdrMap[$col] $hst
  }
  Set-CellFormula $costsDoc $cNsm $hdrR "V" ('IF(C' + $ctrlR + '>0,"Show","Hide")') "" "str"

  # 40 flexible rows
  for ($slot = 1; $slot -le 40; $slot++) {
    $rn = $r1 + $slot - 1
    $cr = $calcStart + $slot - 1
    [void](Ensure-Row $costsDoc $cNsm $rn "17" "1")
    Set-CellText    $costsDoc $cNsm $rn "B" "Global" $sStgLeft
    Set-CellEmpty   $costsDoc $cNsm $rn "C" $sGlInner
    Set-CellEmpty   $costsDoc $cNsm $rn "D" $c260["D"]
    Set-CellText    $costsDoc $cNsm $rn "E" "Fixed" $c260["E"]
    Set-CellEmpty   $costsDoc $cNsm $rn "F" $c260["F"]
    Set-CellEmpty   $costsDoc $cNsm $rn "G" $c260["G"]
    $fH = "IF(T$rn<0,0,IF(E$rn=`"Per Lot`",IF(T$rn>0,N(INDEX(Rev_StgLots,T$rn)),N(Rev_TotLots)),IF(F$rn=`"`",1,N(F$rn)))*N(G$rn)/IF(AND(In_GSTBasis_CUST$kn=`"Inc GST`",OR(M$rn=TRUE,M$rn=`"Y`")),1+In_GSTRate,1))"
    Set-CellFormula $costsDoc $cNsm $rn "H" $fH $c260["H"]
    Set-CellEmpty   $costsDoc $cNsm $rn "I" $c260["I"]
    Set-CellEmpty   $costsDoc $cNsm $rn "J" $c260["J"]
    Set-CellText    $costsDoc $cNsm $rn "K" "M" $c260["K"]
    Set-CellText    $costsDoc $cNsm $rn "L" "R" $c260["L"]
    Set-CellText    $costsDoc $cNsm $rn "M" "Y" $c260["M"]
    $fN = "IF(OR(T$rn<0,H$rn=0),`"`",TEXT(EDATE(In_Start,MAX(1,N(I$rn))-1),`"mmm-yy`")&IF(MAX(1,N(J$rn))>1,`" $ENDASH `"&TEXT(EDATE(In_Start,MAX(1,N(I$rn))+MAX(1,N(J$rn))-2),`"mmm-yy`"),`"`"))"
    Set-CellFormula $costsDoc $cNsm $rn "N" $fN $c260["N"] "str"
    Set-CellFormula $costsDoc $cNsm $rn "O" "Calc!I$cr" $c260["O"]
    Set-CellNum     $costsDoc $cNsm $rn "P" "0" $c260["P"]
    Set-CellFormula $costsDoc $cNsm $rn "Q" "O$rn-P$rn" $c260["Q"]
    Set-CellEmpty   $costsDoc $cNsm $rn "R" $c260["R"]
    $fS = "IF(C$rn=`"`",`"`",IFERROR(LEFT(C$rn,FIND(`" $ENDASH `",C$rn)-1),C$rn&`"`"))"
    Set-CellFormula $costsDoc $cNsm $rn "S" $fS $c260["S"] "str"
    $fT = "IF($slot>Sel_CUST$kn,-1,IF(OR(B$rn=`"`",B$rn=`"Global`"),0,IFERROR(MATCH(B$rn,StgName,0),0)))"
    Set-CellFormula $costsDoc $cNsm $rn "T" $fT $c260["T"]
    Set-CellFormula $costsDoc $cNsm $rn "U" "IF(OR(T$rn<0,H$rn=0),0,MAX(1,N(I$rn))+MAX(1,N(J$rn))-1)" $c260["U"]
    Set-CellFormula $costsDoc $cNsm $rn "V" "IF(T$rn<0,`"Hide`",`"Show`")" $c260["V"] "str"
    Set-CellEmpty   $costsDoc $cNsm $rn "W" "475"
  }

  # Total row
  [void](Ensure-Row $costsDoc $cNsm $totR "18" "1")
  Set-CellFormula $costsDoc $cNsm $totR "D" ('"TOTAL "&UPPER(D' + $base + ')') $sTotLbl "str"
  Set-CellFormula $costsDoc $cNsm $totR "H" "SUM(H${r1}:H${r40})" $sTotCurr
  Set-CellFormula $costsDoc $cNsm $totR "O" "SUM(O${r1}:O${r40})" $sTotCurr
  Set-CellFormula $costsDoc $cNsm $totR "V" ('IF(C' + $ctrlR + '>0,"Show","Hide")') "" "str"

  $custStgSqrefs += "B${r1}:B${r40}"
  $custGLSqrefs += "C${r1}:C${r40}"
  $custQtySqrefs += "E${r1}:E${r40}"
  $custSprSqrefs += "K${r1}:K${r40}"
  $custEscSqrefs += "L${r1}:L${r40}"
  $custYnSqrefs += "M${r1}:M${r40}"
  $custFundSqrefs += "R${r1}:R${r40}"
}

# 5f. Update Costs GL-code DV sqref (B -> C, plus Complex Land tranche rows & Custom Sections)
foreach ($dv in $costsDoc.SelectNodes("//m:dataValidations/m:dataValidation", $cNsm)) {
  $f1 = $dv.SelectSingleNode("m:formula1", $cNsm)
  if ($null -ne $f1 -and $f1.InnerText -eq "L_GL") {
    $sq = $dv.GetAttribute("sqref")
    $newSq = [regex]::Replace($sq, '\bB(\d+)', 'C$1')
    $extra = @()
    for ($p = 0; $p -lt 8; $p++) { $b = 35 + $p * 11; $extra += "C$($b+3):C$($b+7)" }
    $extra += $custGLSqrefs
    $dv.SetAttribute("sqref", ($newSq + " " + ($extra -join " ")))
  }
}
Add-DV $costsDoc $cNsm "list" ($custStgSqrefs -join " ") "L_CustStage"
Add-DV $costsDoc $cNsm "list" ($custQtySqrefs -join " ") '"Fixed,Per Lot"'
Add-DV $costsDoc $cNsm "list" ($custSprSqrefs -join " ") '"M,Q,A,S"'
Add-DV $costsDoc $cNsm "list" ($custEscSqrefs -join " ") '"N,S,R"'
Add-DV $costsDoc $cNsm "list" ($custYnSqrefs -join " ") "L_YN"
Add-DV $costsDoc $cNsm "list" ($custFundSqrefs -join " ") "L_StageL"
Add-DV $costsDoc $cNsm "list" ($custBasisSqrefs -join " ") '"Ex GST,Inc GST"'
Add-DV $costsDoc $cNsm "whole" "C1575 C1620 C1665" "0"

Set-CellText $costsDoc $cNsm 1 "V" "v44"
Sort-WorksheetChildren $costsDoc
Write-Output "Built Custom Cost Sections 10..12 (rows 1574..1707) and bumped Costs!V1 -> v44."

# ==============================================================================
# 6. BUDGET LINES, GL CODES, SETUP: Update Costs!B -> C and Costs!W -> AK refs
# ==============================================================================
$blDoc = Load-XmlFromZip $srcZip $sheetPath["Budget Lines"]
$blNsm = New-Object System.Xml.XmlNamespaceManager($blDoc.NameTable)
$blNsm.AddNamespace("m", $NS_M)
$blUpd = 0
foreach ($f in $blDoc.SelectNodes("//m:f", $blNsm)) {
  if ($f.InnerText -match 'Costs!\$?[BW]') {
    $f.InnerText = Replace-CostColRefs $f.InnerText
    $blUpd++
  }
}
Sort-WorksheetChildren $blDoc
Write-Output "Updated $blUpd Budget Lines formula refs."

$glDoc = Load-XmlFromZip $srcZip $sheetPath["GL Codes"]
$glNsm = New-Object System.Xml.XmlNamespaceManager($glDoc.NameTable)
$glNsm.AddNamespace("m", $NS_M)
$glUpd = 0
foreach ($f in $glDoc.SelectNodes("//m:f", $glNsm)) {
  if ($f.InnerText -match 'Costs!\$?[BW]') {
    $t = Replace-CostColRefs $f.InnerText
    $addr = $f.ParentNode.GetAttribute("r")
    if ($addr -match '^F(\d+)$' -and $t.EndsWith(")")) {
      $gr = $Matches[1]
      $t = $t.Substring(0, $t.Length - 1) + "+SUMIF(Costs!`$C`$1577:`$C`$1706,`$B$gr&`" $ENDASH*`",Costs!`$O`$1577:`$O`$1706)+SUMIF(Costs!`$C`$1577:`$C`$1706,`$B$gr,Costs!`$O`$1577:`$O`$1706))"
    }
    $f.InnerText = $t
    $glUpd++
  }
}
Sort-WorksheetChildren $glDoc
Write-Output "Updated $glUpd GL Codes formula refs (incl. Custom Sections)."

$setDoc = Load-XmlFromZip $srcZip $sheetPath["Setup"]
$setNsm = New-Object System.Xml.XmlNamespaceManager($setDoc.NameTable)
$setNsm.AddNamespace("m", $NS_M)
$setL76 = $setDoc.SelectSingleNode("//m:c[@r='L76']/m:f", $setNsm)
if ($null -ne $setL76) { $setL76.InnerText = Replace-CostColRefs $setL76.InnerText }
Sort-WorksheetChildren $setDoc
Write-Output "Updated Setup!L76 Costs!W -> AK."

# ==============================================================================
# 7. CALC: Update Costs!W -> AK, add 120 Custom rows (1930..2049) + rollups
# ==============================================================================
$calcDoc = Load-XmlFromZip $srcZip $sheetPath["Calc"]
$kNsm = New-Object System.Xml.XmlNamespaceManager($calcDoc.NameTable)
$kNsm.AddNamespace("m", $NS_M)
$kFix = 0
foreach ($f in $calcDoc.SelectNodes("//m:f", $kNsm)) {
  if ($f.InnerText -match 'Costs!\$?W\$?\d') {
    $f.InnerText = Replace-CostColRefs $f.InnerText
    $kFix++
  }
}
Write-Output "Updated $kFix Calc Costs!W -> AK refs."

for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $cBase = $custBases[$k]
  $cR1 = $cBase + 3
  $calcBase = $custCalcStarts[$k]
  for ($slot = 1; $slot -le 40; $slot++) {
    $cr = $calcBase + $slot - 1
    $sr = $cR1 + $slot - 1
    [void](Ensure-Row $calcDoc $kNsm $cr)
    Set-CellFormula $calcDoc $kNsm $cr "A" ('IF(AND(N(D' + $cr + ')=0,Costs!$R$' + $sr + '<>""),IFERROR(MATCH(Costs!$R$' + $sr + ',StgName,0),0),0)')
    Set-CellText    $calcDoc $kNsm $cr "B" ("CUST" + $kn) "34"
    Set-CellFormula $calcDoc $kNsm $cr "C" ('IF(Costs!T' + $sr + '<0,"",Costs!D' + $sr + ')') "76" "str"
    Set-CellFormula $calcDoc $kNsm $cr "D" "Costs!T$sr" "78"
    Set-CellFormula $calcDoc $kNsm $cr "E" "Costs!H$sr" "124"
    Set-CellFormula $calcDoc $kNsm $cr "F" "IFERROR(MAX(1,N(Costs!I$sr)),1)" "77"
    Set-CellFormula $calcDoc $kNsm $cr "G" "IFERROR(MAX(1,N(Costs!J$sr)),1)" "77"
    Set-CellFormula $calcDoc $kNsm $cr "H" ('IF(OR(Costs!K' + $sr + '="Y",Costs!K' + $sr + '="S"),"S",IF(Costs!K' + $sr + '="Q","Q",IF(Costs!K' + $sr + '="A","A","M")))&IF(Costs!L' + $sr + '="S","S",IF(OR(Costs!L' + $sr + '="Y",Costs!L' + $sr + '="R"),"R","N"))') "78" "str"
    Set-CellFormula $calcDoc $kNsm $cr "I" "SUM(K${cr}:IP${cr})" "115"
    Set-CellFormula $calcDoc $kNsm $cr "J" ('Costs!S' + $sr + '&""') "" "str"
    $crRow = Ensure-Row $calcDoc $kNsm $cr
    for ($ci = 11; $ci -le 250; $ci++) {
      $col = Idx-ToCol $ci
      $mf = 'IF(AND(' + $col + '$3>=$F' + $cr + ',' + $col + '$3<$F' + $cr + '+$G' + $cr + '),$E' + $cr + '*IF(LEFT($H' + $cr + ',1)="S",(COS(PI()*(' + $col + '$3-$F' + $cr + ')/$G' + $cr + ')-COS(PI()*(' + $col + '$3-$F' + $cr + '+1)/$G' + $cr + '))/2,IF(LEFT($H' + $cr + ',1)="Q",IF(MOD(' + $col + '$3-$F' + $cr + ',3)=0,1/(INT(($G' + $cr + '-1)/3)+1),0),IF(LEFT($H' + $cr + ',1)="A",IF(MOD(' + $col + '$3-$F' + $cr + ',12)=0,1/(INT(($G' + $cr + '-1)/12)+1),0),1/$G' + $cr + ')))*IF(RIGHT($H' + $cr + ',1)="R",' + $col + '$1870,IF(RIGHT($H' + $cr + ',1)="S",INDEX($K$1870:$IP$1870,1,MIN(240,MAX(1,$F' + $cr + '))),1)),0)'
      $cEl = $calcDoc.CreateElement("c", $NS_M)
      $cEl.SetAttribute("r", "$col$cr")
      $cEl.SetAttribute("s", "116")
      $fEl = $calcDoc.CreateElement("f", $NS_M)
      $fEl.InnerText = $mf
      [void]$cEl.AppendChild($fEl)
      [void]$crRow.AppendChild($cEl)
    }
  }
  $subR = $custSubRows[$k]
  $subRowEl = Ensure-Row $calcDoc $kNsm $subR
  Set-CellText    $calcDoc $kNsm $subR "C" ("Custom Section " + $kn + " Subtotal") "76"
  Set-CellFormula $calcDoc $kNsm $subR "I" "SUM(K${subR}:IP${subR})" "115"
  $cs1 = $calcBase; $cs2 = $calcBase + 39
  for ($ci = 11; $ci -le 250; $ci++) {
    $col = Idx-ToCol $ci
    $cEl = $calcDoc.CreateElement("c", $NS_M)
    $cEl.SetAttribute("r", "$col$subR")
    $cEl.SetAttribute("s", "130")
    $fEl = $calcDoc.CreateElement("f", $NS_M)
    $fEl.InnerText = "SUM(${col}${cs1}:${col}${cs2})"
    [void]$cEl.AppendChild($fEl)
    [void]$subRowEl.AppendChild($cEl)
  }
}
$totRowEl = Ensure-Row $calcDoc $kNsm 2053
Set-CellText    $calcDoc $kNsm 2053 "C" "Total Custom Cost Sections" "76"
Set-CellFormula $calcDoc $kNsm 2053 "I" "SUM(K2053:IP2053)" "115"
for ($ci = 11; $ci -le 250; $ci++) {
  $col = Idx-ToCol $ci
  $cEl = $calcDoc.CreateElement("c", $NS_M)
  $cEl.SetAttribute("r", "$col`2053")
  $cEl.SetAttribute("s", "130")
  $fEl = $calcDoc.CreateElement("f", $NS_M)
  $fEl.InnerText = "SUM(${col}2050:${col}2052)"
  [void]$cEl.AppendChild($fEl)
  [void]$totRowEl.AppendChild($cEl)
}

# Update Calc R1099 (TOTAL DEVELOPMENT COSTS) shared masters
foreach ($f in $calcDoc.SelectNodes("//m:sheetData/m:row[@r='1099']/m:c/m:f[@t='shared' and @ref]", $kNsm)) {
  if ($f.InnerText -match '\+K1616|\+BW1616|\+EI1616|\+GU1616') {
    $mc = $f.ParentNode.GetAttribute("r") -replace '\d+', ''
    $f.InnerText = $f.InnerText + "+${mc}2053"
  }
}
# Update Calc R1103..R1153 (COSTS BY STAGE) horizontal monthly shared masters only (skip col I vertical SUM!)
for ($sr = 1103; $sr -le 1153; $sr++) {
  $stg = $sr - 1103
  foreach ($f in $calcDoc.SelectNodes("//m:sheetData/m:row[@r='$sr']/m:c/m:f[@t='shared' and @ref]", $kNsm)) {
    $mc = $f.ParentNode.GetAttribute("r") -replace '\d+', ''
    if ($mc -eq "I") { continue }
    $f.InnerText = $f.InnerText + "+SUMIF(`$D`$1930:`$D`$2049,$stg,${mc}`$1930:${mc}`$2049)"
  }
}
# Update Calc I1154 (Check) & I1156 (Project end month)
Set-CellFormula $calcDoc $kNsm 1154 "I" "ROUND(SUM(I1103:I1153)-SUM(I1162:I1167)-I1616-I2053,0)" "116"
$f1156 = $calcDoc.SelectSingleNode("//m:c[@r='I1156']/m:f", $kNsm)
if ($null -ne $f1156) {
  $f1156.InnerText = ($f1156.InnerText -replace '\)$', ',MAX(Costs!U1577:U1616),MAX(Costs!U1622:U1661),MAX(Costs!U1667:U1706))')
}
Sort-WorksheetChildren $calcDoc
Write-Output "Added Calc rows 1930..2053 (Custom Sections 1..3) and updated rollups."

# ==============================================================================
# 8. STANDARD FEES: Add 3 hidden mirrored Custom Section blocks (815..947)
# ==============================================================================
$sfDoc = Load-XmlFromZip $srcZip $sheetPath["Standard Fees"]
$sfNsm = New-Object System.Xml.XmlNamespaceManager($sfDoc.NameTable)
$sfNsm.AddNamespace("m", $NS_M)
$sfBases = @(815, 860, 905)
$sfHeaders = @{
  B="Description"; C="Qty Basis"; D="Qty"; E="Unit Rate ($)"; F="Total ($)";
  G="Spread (M/Q/A/S)"; H="Escalate (N/S/R)"; I="GL code"; J="Notes"
}
for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $sb = $sfBases[$k]
  [void](Ensure-Row $sfDoc $sfNsm $sb "17" "1")
  Set-CellFormula $sfDoc $sfNsm $sb "B" ("In_CustName" + $kn) "45" "str"
  foreach ($col in @("C","D","E","F","G","H","I","J")) { Set-CellEmpty $sfDoc $sfNsm $sb $col "45" }

  [void](Ensure-Row $sfDoc $sfNsm ($sb + 1) "15" "1")
  Set-CellText $sfDoc $sfNsm ($sb + 1) "B" "No. of rows (0-40)" "15"
  Set-CellNum  $sfDoc $sfNsm ($sb + 1) "F" "0" "38"

  [void](Ensure-Row $sfDoc $sfNsm ($sb + 2) "30" "1")
  foreach ($col in $sfHeaders.Keys) {
    $st = if ($col -eq "J") { "632" } else { "40" }
    Set-CellText $sfDoc $sfNsm ($sb + 2) $col $sfHeaders[$col] $st
  }

  for ($slot = 1; $slot -le 40; $slot++) {
    $rn = $sb + 2 + $slot
    [void](Ensure-Row $sfDoc $sfNsm $rn "15" "1")
    Set-CellEmpty   $sfDoc $sfNsm $rn "B" "43"
    Set-CellText    $sfDoc $sfNsm $rn "C" "Fixed" "48"
    Set-CellEmpty   $sfDoc $sfNsm $rn "D" "138"
    Set-CellEmpty   $sfDoc $sfNsm $rn "E" "122"
    Set-CellFormula $sfDoc $sfNsm $rn "F" "IF(B$rn=`"`",0,IF(C$rn=`"Per Lot`",Rev_TotLots,IF(D$rn=`"`",1,N(D$rn)))*N(E$rn))" "116"
    Set-CellText    $sfDoc $sfNsm $rn "G" "M" "48"
    Set-CellText    $sfDoc $sfNsm $rn "H" "R" "48"
    Set-CellEmpty   $sfDoc $sfNsm $rn "I" "43"
    Set-CellEmpty   $sfDoc $sfNsm $rn "J" "633"
    Set-CellFormula $sfDoc $sfNsm $rn "K" "IF($slot<=`$F`$$($sb+1),`"Show`",`"Hide`")" "" "str"
  }
}
Sort-WorksheetChildren $sfDoc
Write-Output "Added 3 hidden Custom Section template blocks on Standard Fees (rows 815..947)."

# ==============================================================================
# 9. USER GUIDE & WORKBOOK DEFINED NAMES
# ==============================================================================
$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
$ugNsm = New-Object System.Xml.XmlNamespaceManager($ugDoc.NameTable)
$ugNsm.AddNamespace("m", $NS_M)
Set-CellText $ugDoc $ugNsm 2 "H" "v44  |  xFEASO"
Sort-WorksheetChildren $ugDoc

Upsert-DefinedName $wbDoc $wbNsm "Hide_Inputs" "Costs!`$V`$2:`$V`$1710"
Upsert-DefinedName $wbDoc $wbNsm "L_CustStage" "Lists!`$AM`$4:`$AM`$54"
Upsert-DefinedName $wbDoc $wbNsm "Cust_ActiveCnt" "Costs!`$Y`$1574"
for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1; $b = $custBases[$k]
  Upsert-DefinedName $wbDoc $wbNsm "In_CustName$kn" "Costs!`$D`$$b"
  Upsert-DefinedName $wbDoc $wbNsm "Sel_CUST$kn" "Costs!`$C`$$($b+1)"
  Upsert-DefinedName $wbDoc $wbNsm "In_GSTBasis_CUST$kn" "Costs!`$G`$$b"
}

# ==============================================================================
# 10. WRITE OUTPUT ZIP
# ==============================================================================
$overrides = @{}
$overrides["xl/workbook.xml"]             = Get-XmlBytes $wbDoc
$overrides["xl/styles.xml"]               = Get-XmlBytes $stDoc
$overrides[$sheetPath["Lists"]]           = Get-XmlBytes $listsDoc
$overrides[$sheetPath["Summary"]]         = Get-XmlBytes $sumDoc
$overrides[$sheetPath["Cashflow"]]        = Get-XmlBytes $cfDoc
$overrides[$sheetPath["Costs"]]           = Get-XmlBytes $costsDoc
$overrides[$sheetPath["Budget Lines"]]    = Get-XmlBytes $blDoc
$overrides[$sheetPath["GL Codes"]]        = Get-XmlBytes $glDoc
$overrides[$sheetPath["Setup"]]           = Get-XmlBytes $setDoc
$overrides[$sheetPath["Calc"]]            = Get-XmlBytes $calcDoc
$overrides[$sheetPath["Standard Fees"]]   = Get-XmlBytes $sfDoc
$overrides[$sheetPath["User Guide"]]      = Get-XmlBytes $ugDoc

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

Write-Output ("Built " + $OutPath + " (" + (Get-Item $OutPath).Length + " bytes, patched " + $overrides.Count + " XML parts)")
