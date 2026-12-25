param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v44.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v45.xlsx"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
$NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
$NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
$ENDASH = [string][char]0x2013
$CHECK  = [string][char]0x2713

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

function Remove-RowsInRange([xml]$doc, $nsm, [int]$rMin, [int]$rMax) {
  $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
  foreach ($ex in @($sd.SelectNodes("m:row", $nsm))) {
    $rn = [int]$ex.GetAttribute("r")
    if ($rn -ge $rMin -and $rn -le $rMax) { [void]$sd.RemoveChild($ex) }
  }
}

function Insert-RowInOrder([xml]$doc, $nsm, $rowEl, [int]$rn) {
  $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
  foreach ($ex in @($sd.SelectNodes("m:row", $nsm))) {
    if ([int]$ex.GetAttribute("r") -gt $rn) {
      [void]$sd.InsertBefore($rowEl, $ex)
      return
    }
  }
  [void]$sd.AppendChild($rowEl)
}

function Add-FastCell([xml]$doc, $rowEl, [int]$rn, [string]$colL, [string]$styleIdx = "", [string]$kind = "empty", [string]$val = "", [string]$tAttr = "") {
  $c = $doc.CreateElement("c", $NS_M)
  $c.SetAttribute("r", "$colL$rn")
  if ($styleIdx -ne "") { $c.SetAttribute("s", $styleIdx) }
  if ($kind -eq "text") {
    $c.SetAttribute("t", "inlineStr")
    $isEl = $doc.CreateElement("is", $NS_M)
    $tEl = $doc.CreateElement("t", $NS_M)
    if ($val -match '^\s|\s$') { $tEl.SetAttribute("xml:space", "preserve") }
    $tEl.InnerText = $val
    [void]$isEl.AppendChild($tEl)
    [void]$c.AppendChild($isEl)
  } elseif ($kind -eq "num") {
    $vEl = $doc.CreateElement("v", $NS_M)
    $vEl.InnerText = $val
    [void]$c.AppendChild($vEl)
  } elseif ($kind -eq "formula") {
    if ($tAttr -ne "") { $c.SetAttribute("t", $tAttr) }
    $fEl = $doc.CreateElement("f", $NS_M)
    $fEl.InnerText = $val
    [void]$c.AppendChild($fEl)
  }
  [void]$rowEl.AppendChild($c)
  return $c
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

function Upsert-DefinedName([xml]$wbDoc, $wbNsm, [string]$name, [string]$formula, [string]$localSheetId = "") {
  $dns = $wbDoc.SelectSingleNode("//m:definedNames", $wbNsm)
  $ex = if ($localSheetId -eq "") {
    $dns.SelectSingleNode("m:definedName[@name='$name' and not(@localSheetId)]", $wbNsm)
  } else {
    $dns.SelectSingleNode("m:definedName[@name='$name' and @localSheetId='$localSheetId']", $wbNsm)
  }
  if ($null -eq $ex) {
    $ex = $wbDoc.CreateElement("definedName", $NS_M)
    $ex.SetAttribute("name", $name)
    if ($localSheetId -ne "") { $ex.SetAttribute("localSheetId", $localSheetId) }
    [void]$dns.AppendChild($ex)
  }
  $ex.InnerText = $formula
}

function Remove-DefinedName([xml]$wbDoc, $wbNsm, [string]$name) {
  $dns = $wbDoc.SelectSingleNode("//m:definedNames", $wbNsm)
  foreach ($ex in @($dns.SelectNodes("m:definedName[@name='$name']", $wbNsm))) {
    [void]$dns.RemoveChild($ex)
  }
}

function Set-PrintSetup([xml]$doc, $nsm, [string]$orient, [string]$fitW, [string]$fitH, [string]$mL, [string]$mR, [string]$mT, [string]$mB, [string]$mH, [string]$mF, [string]$footerText) {
  $ws = $doc.DocumentElement
  $po = $ws.SelectSingleNode("m:printOptions", $nsm)
  if ($null -eq $po) { $po = $doc.CreateElement("printOptions", $NS_M); [void]$ws.AppendChild($po) }
  $po.SetAttribute("horizontalCentered", "1")

  $pm = $ws.SelectSingleNode("m:pageMargins", $nsm)
  if ($null -eq $pm) { $pm = $doc.CreateElement("pageMargins", $NS_M); [void]$ws.AppendChild($pm) }
  $pm.SetAttribute("left", $mL)
  $pm.SetAttribute("right", $mR)
  $pm.SetAttribute("top", $mT)
  $pm.SetAttribute("bottom", $mB)
  $pm.SetAttribute("header", $mH)
  $pm.SetAttribute("footer", $mF)

  $ps = $ws.SelectSingleNode("m:pageSetup", $nsm)
  if ($null -eq $ps) { $ps = $doc.CreateElement("pageSetup", $NS_M); [void]$ws.AppendChild($ps) }
  $ps.SetAttribute("paperSize", "9")
  $ps.SetAttribute("orientation", $orient)
  $ps.SetAttribute("fitToWidth", $fitW)
  $ps.SetAttribute("fitToHeight", $fitH)

  $sp = $ws.SelectSingleNode("m:sheetPr", $nsm)
  if ($null -eq $sp) { $sp = $doc.CreateElement("sheetPr", $NS_M); [void]$ws.PrependChild($sp) }
  $psPr = $sp.SelectSingleNode("m:pageSetUpPr", $nsm)
  if ($null -eq $psPr) { $psPr = $doc.CreateElement("pageSetUpPr", $NS_M); [void]$sp.AppendChild($psPr) }
  $psPr.SetAttribute("fitToPage", "1")

  $hf = $ws.SelectSingleNode("m:headerFooter", $nsm)
  if ($null -eq $hf) { $hf = $doc.CreateElement("headerFooter", $NS_M); [void]$ws.AppendChild($hf) }
  $of = $hf.SelectSingleNode("m:oddFooter", $nsm)
  if ($null -eq $of) { $of = $doc.CreateElement("oddFooter", $NS_M); [void]$hf.AppendChild($of) }
  $of.InnerText = $footerText
}

function Clone-Xf([xml]$stDoc, $stNsm, $xfsEl, [int]$baseId, [hashtable]$attrs = @{}) {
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

function Update-SummaryRowRefs([string]$f, [hashtable]$map) {
  # Tokenize Summary!$H$NN or Summary!HNN refs first to prevent chained collisions
  $res = [regex]::Replace($f, 'Summary!(\$?H\$?)(\d+)\b', {
    param($m)
    $rn = $m.Groups[2].Value
    if ($map.ContainsKey($rn)) { return "Summary!" + $m.Groups[1].Value + $map[$rn] }
    return $m.Value
  })
  return $res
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
$sheetIdx = @{}
$si = 0
foreach ($s in $wbDoc.SelectNodes("//m:sheets/m:sheet", $wbNsm)) {
  $sn = $s.GetAttribute("name")
  $sheetPath[$sn] = $rmap[$s.GetAttribute("id", $NS_R)]
  $sheetIdx[$sn] = [string]$si
  $si++
}

$stNsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
$stNsm.AddNamespace("m", $NS_M)
$xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $stNsm)

# ==============================================================================
# 1. STYLES: Strip stray left:medium border on Costs!C254 (clone xf 468 -> borderId 35)
# ==============================================================================
$sC254Clean = Clone-Xf $stDoc $stNsm $xfsEl 468 @{ borderId = 35 }
Write-Output "Cloned sC254Clean=$sC254Clean (xf 468 with borderId=35, no left border)."

# ==============================================================================
# 2. CHART2: Match Loan 1..20 series colours to Loans tab 20-colour spectrum
# ==============================================================================
$loanHex = @(
  "1E3A8A","15803D","B45309","7C3AED","0F766E",
  "BE123C","0369A1","C2410C","6D28D9","4D7C0F",
  "9D174D","1D4ED8","A16207","0E7490","991B1B",
  "334155","047857","86198F","9A3412","3730A3"
)
$c2Doc = Load-XmlFromZip $srcZip "xl/charts/chart2.xml"
$c2Nsm = New-Object System.Xml.XmlNamespaceManager($c2Doc.NameTable)
$c2Nsm.AddNamespace("c", $NS_C)
$c2Nsm.AddNamespace("a", $NS_A)
$c2Updated = 0
foreach ($ser in $c2Doc.SelectNodes("//c:ser", $c2Nsm)) {
  $idxNode = $ser.SelectSingleNode("c:idx", $c2Nsm)
  if ($null -eq $idxNode) { continue }
  $idx = [int]$idxNode.GetAttribute("val")
  if ($idx -ge 1 -and $idx -le 20) {
    $clr = $ser.SelectSingleNode("c:spPr/a:solidFill/a:srgbClr", $c2Nsm)
    if ($null -ne $clr) {
      $clr.SetAttribute("val", $loanHex[$idx - 1])
      $c2Updated++
    }
  }
}
Write-Output "Updated $c2Updated Loan series colours in chart2.xml to match Loans tab spectrum."

# ==============================================================================
# 3. DRAWING1: Compact SummaryFundingChart (10 rows tall: 0-based rows 65..75)
# ==============================================================================
$d1Doc = Load-XmlFromZip $srcZip "xl/drawings/drawing1.xml"
$d1Nsm = New-Object System.Xml.XmlNamespaceManager($d1Doc.NameTable)
$d1Nsm.AddNamespace("xdr", $NS_XDR)
$chartMoved = $false
foreach ($anc in $d1Doc.SelectNodes("//xdr:twoCellAnchor", $d1Nsm)) {
  $nv = $anc.SelectSingleNode(".//xdr:cNvPr[@name='SummaryFundingChart']", $d1Nsm)
  if ($null -ne $nv) {
    $anc.SelectSingleNode("xdr:from/xdr:row", $d1Nsm).InnerText = "65"
    $anc.SelectSingleNode("xdr:from/xdr:rowOff", $d1Nsm).InnerText = "0"
    $anc.SelectSingleNode("xdr:to/xdr:row", $d1Nsm).InnerText = "75"
    $anc.SelectSingleNode("xdr:to/xdr:rowOff", $d1Nsm).InnerText = "0"
    $chartMoved = $true
  }
}
if (-not $chartMoved) { throw "Could not find SummaryFundingChart in drawing1.xml" }
Write-Output "Compacted SummaryFundingChart anchor in drawing1.xml to 0-based rows 65..75."

# ==============================================================================
# 4. COSTS: Fix C254, update O1:O2, rebuild Custom Sections 10..12 (10 Global + 50 Stage)
# ==============================================================================
$costsDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
$cNsm = New-Object System.Xml.XmlNamespaceManager($costsDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)

$c254 = $costsDoc.SelectSingleNode("//m:c[@r='C254']", $cNsm)
if ($null -ne $c254) { $c254.SetAttribute("s", $sC254Clean) }

# Update Costs!O1:O2 Summary!H38 -> H40
Set-CellFormula $costsDoc $cNsm 1 "O" "Summary!H40" "683"
Set-CellFormula $costsDoc $cNsm 2 "O" "IF(Rev_TotLots=0,0,Summary!H40/Rev_TotLots)" "681"

# Remove old Custom Section rows 1574..1775
Remove-RowsInRange $costsDoc $cNsm 1574 1775

$custBases = @(1574, 1640, 1706)
$custCalcStarts = @(1930, 1990, 2050)
$custSubRows = @(2110, 2111, 2112)
$custTotCalc = 2113

$custGLSqrefs = @()
$custQtySqrefs = @()
$custSprSqrefs = @()
$custEscSqrefs = @()
$custYnSqrefs = @()
$custFundSqrefs = @()
$custBasisSqrefs = @()

$hdrMap = @{
  B="Stage"; C="GL code"; D="Description"; E="Qty Basis"; F="Qty"; G="Unit Rate ($)";
  H="Total ($ exc GST)"; I="Start month"; J="Span (months)"; K="Spread (M/Q/A/S)";
  L="Escalate (N/S/R)"; M="GST (Y/N)"; N="Cashflow period"; O="Escalated total ($)";
  P="Cost to date ($)"; Q="Remaining ($)"; R="Funding Stage"; W="Notes"
}

$colStyles = @{
  B="747"; C="746"; D="43"; E="48"; F="43"; G="122"; H="116"; I="41"; J="41";
  K="48"; L="48"; M="48"; N="106"; O="124"; P="116"; Q="116"; R="282"; S="10";
  T="63"; U="63"; V="116"; W="475"
}

for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $secNum = 10 + $k
  $base = $custBases[$k]
  $ctrlG = $base + 1
  $ctrlS = $base + 2
  $hdrR = $base + 3
  $r1 = $base + 4
  $r60 = $base + 63
  $totR = $base + 64
  $calcStart = $custCalcStarts[$k]

  # Banner row
  $rowB = $costsDoc.CreateElement("row", $NS_M)
  $rowB.SetAttribute("r", [string]$base); $rowB.SetAttribute("ht", "20"); $rowB.SetAttribute("customHeight", "1"); $rowB.SetAttribute("hidden", "1")
  [void](Add-FastCell $costsDoc $rowB $base "B" "707" "formula" ('"' + $secNum + '. "&UPPER(D' + $base + ')') "str")
  [void](Add-FastCell $costsDoc $rowB $base "C" "707")
  [void](Add-FastCell $costsDoc $rowB $base "D" "707" "text" ("Custom Section " + $kn))
  [void](Add-FastCell $costsDoc $rowB $base "E" "707")
  [void](Add-FastCell $costsDoc $rowB $base "F" "707")
  [void](Add-FastCell $costsDoc $rowB $base "G" "705" "text" "Ex GST")
  [void](Add-FastCell $costsDoc $rowB $base "V" "" "formula" ('IF(OR(C' + $ctrlG + '>0,C' + $ctrlS + '>0),"Show","Hide")') "str")
  if ($k -eq 0) {
    [void](Add-FastCell $costsDoc $rowB $base "Y" "" "formula" 'IF(OR(Sel_CUST1>0,Sel_CUST1_R>0),1,0)+IF(OR(Sel_CUST2>0,Sel_CUST2_R>0),1,0)+IF(OR(Sel_CUST3>0,Sel_CUST3_R>0),1,0)')
  }
  Insert-RowInOrder $costsDoc $cNsm $rowB $base
  $custBasisSqrefs += "G$base"

  # Global count control row (0-10)
  $rowG = $costsDoc.CreateElement("row", $NS_M)
  $rowG.SetAttribute("r", [string]$ctrlG); $rowG.SetAttribute("ht", "18"); $rowG.SetAttribute("customHeight", "1"); $rowG.SetAttribute("hidden", "1")
  [void](Add-FastCell $costsDoc $rowG $ctrlG "B" "483" "text" "Global rows (0-10)")
  [void](Add-FastCell $costsDoc $rowG $ctrlG "C" "44" "num" "0")
  [void](Add-FastCell $costsDoc $rowG $ctrlG "F" "483" "formula" ('"Global: "&C' + $ctrlG + '&" of 10"') "str")
  [void](Add-FastCell $costsDoc $rowG $ctrlG "V" "" "text" "Hide")
  Insert-RowInOrder $costsDoc $cNsm $rowG $ctrlG

  # Per-stage count control row (0-50 / stages)
  $rowS = $costsDoc.CreateElement("row", $NS_M)
  $rowS.SetAttribute("r", [string]$ctrlS); $rowS.SetAttribute("ht", "18"); $rowS.SetAttribute("customHeight", "1"); $rowS.SetAttribute("hidden", "1")
  [void](Add-FastCell $costsDoc $rowS $ctrlS "B" "483" "text" "Rows per stage (0-50)")
  [void](Add-FastCell $costsDoc $rowS $ctrlS "C" "44" "num" "0")
  [void](Add-FastCell $costsDoc $rowS $ctrlS "F" "483" "formula" ('"Per stage: "&C' + $ctrlS + '&" x "&In_NStages&" = "&MIN(50,C' + $ctrlS + '*In_NStages)&" of 50"') "str")
  [void](Add-FastCell $costsDoc $rowS $ctrlS "V" "" "text" "Hide")
  Insert-RowInOrder $costsDoc $cNsm $rowS $ctrlS

  # Header row (emit V before W to preserve strict ascending column order)
  $rowH = $costsDoc.CreateElement("row", $NS_M)
  $rowH.SetAttribute("r", [string]$hdrR); $rowH.SetAttribute("ht", "28"); $rowH.SetAttribute("customHeight", "1"); $rowH.SetAttribute("hidden", "1")
  foreach ($col in @("B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q","R")) {
    $hst = if ($col -eq "B") { "461" } else { "462" }
    [void](Add-FastCell $costsDoc $rowH $hdrR $col $hst "text" $hdrMap[$col])
  }
  [void](Add-FastCell $costsDoc $rowH $hdrR "V" "" "formula" ('IF(OR(C' + $ctrlG + '>0,C' + $ctrlS + '>0),"Show","Hide")') "str")
  [void](Add-FastCell $costsDoc $rowH $hdrR "W" "465" "text" $hdrMap["W"])
  Insert-RowInOrder $costsDoc $cNsm $rowH $hdrR

  # 10 Global rows (offset 0..9) + 50 Per-Stage rows (offset 10..59)
  for ($i = 0; $i -lt 60; $i++) {
    $rn = $r1 + $i
    $cr = $calcStart + $i
    $isGlobal = ($i -lt 10)
    $slot = if ($isGlobal) { $i + 1 } else { $i - 9 }
    $row = $costsDoc.CreateElement("row", $NS_M)
    $row.SetAttribute("r", [string]$rn); $row.SetAttribute("ht", "17"); $row.SetAttribute("customHeight", "1"); $row.SetAttribute("hidden", "1")

    $fB = "IF(T$rn<0,`"`",IF(T$rn=0,`"Global`",INDEX(StgName,T$rn)))"
    $fH = "IF(T$rn<0,0,IF(E$rn=`"Per Lot`",IF(T$rn>0,N(INDEX(Rev_StgLots,T$rn)),N(Rev_TotLots)),IF(F$rn=`"`",1,N(F$rn)))*N(G$rn)/IF(AND(In_GSTBasis_CUST$kn=`"Inc GST`",OR(M$rn=TRUE,M$rn=`"Y`")),1+In_GSTRate,1))"
    $fN = "IF(OR(T$rn<0,H$rn=0),`"`",TEXT(EDATE(In_Start,MAX(1,N(I$rn))-1),`"mmm-yy`")&IF(MAX(1,N(J$rn))>1,`" $ENDASH `"&TEXT(EDATE(In_Start,MAX(1,N(I$rn))+MAX(1,N(J$rn))-2),`"mmm-yy`"),`"`"))"
    $fS = "IF(C$rn=`"`",`"`",IFERROR(LEFT(C$rn,FIND(`" $ENDASH `",C$rn)-1),C$rn&`"`"))"
    $fT = if ($isGlobal) {
      "IF($slot>Sel_CUST$kn,-1,0)"
    } else {
      "IF(OR(Sel_CUST${kn}_R=0,$slot>Sel_CUST${kn}_R*In_NStages),-1,INT(($slot-1)/Sel_CUST${kn}_R)+1)"
    }
    $fU = "IF(OR(T$rn<0,H$rn=0),0,MAX(1,N(I$rn))+MAX(1,N(J$rn))-1)"
    $fV = "IF(T$rn<0,`"Hide`",`"Show`")"

    [void](Add-FastCell $costsDoc $row $rn "B" $colStyles["B"] "formula" $fB "str")
    [void](Add-FastCell $costsDoc $row $rn "C" $colStyles["C"])
    [void](Add-FastCell $costsDoc $row $rn "D" $colStyles["D"])
    [void](Add-FastCell $costsDoc $row $rn "E" $colStyles["E"] "text" "Fixed")
    [void](Add-FastCell $costsDoc $row $rn "F" $colStyles["F"])
    [void](Add-FastCell $costsDoc $row $rn "G" $colStyles["G"])
    [void](Add-FastCell $costsDoc $row $rn "H" $colStyles["H"] "formula" $fH)
    [void](Add-FastCell $costsDoc $row $rn "I" $colStyles["I"])
    [void](Add-FastCell $costsDoc $row $rn "J" $colStyles["J"])
    [void](Add-FastCell $costsDoc $row $rn "K" $colStyles["K"] "text" "M")
    [void](Add-FastCell $costsDoc $row $rn "L" $colStyles["L"] "text" "R")
    [void](Add-FastCell $costsDoc $row $rn "M" $colStyles["M"] "text" "Y")
    [void](Add-FastCell $costsDoc $row $rn "N" $colStyles["N"] "formula" $fN "str")
    [void](Add-FastCell $costsDoc $row $rn "O" $colStyles["O"] "formula" "Calc!I$cr")
    [void](Add-FastCell $costsDoc $row $rn "P" $colStyles["P"] "num" "0")
    [void](Add-FastCell $costsDoc $row $rn "Q" $colStyles["Q"] "formula" "O$rn-P$rn")
    [void](Add-FastCell $costsDoc $row $rn "R" $colStyles["R"])
    [void](Add-FastCell $costsDoc $row $rn "S" $colStyles["S"] "formula" $fS "str")
    [void](Add-FastCell $costsDoc $row $rn "T" $colStyles["T"] "formula" $fT)
    [void](Add-FastCell $costsDoc $row $rn "U" $colStyles["U"] "formula" $fU)
    [void](Add-FastCell $costsDoc $row $rn "V" $colStyles["V"] "formula" $fV "str")
    [void](Add-FastCell $costsDoc $row $rn "W" $colStyles["W"])
    Insert-RowInOrder $costsDoc $cNsm $row $rn
  }

  # Total row
  $rowT = $costsDoc.CreateElement("row", $NS_M)
  $rowT.SetAttribute("r", [string]$totR); $rowT.SetAttribute("ht", "18"); $rowT.SetAttribute("customHeight", "1"); $rowT.SetAttribute("hidden", "1")
  [void](Add-FastCell $costsDoc $rowT $totR "D" "476" "formula" ('"TOTAL "&UPPER(D' + $base + ')') "str")
  [void](Add-FastCell $costsDoc $rowT $totR "H" "477" "formula" "SUM(H${r1}:H${r60})")
  [void](Add-FastCell $costsDoc $rowT $totR "O" "477" "formula" "SUM(O${r1}:O${r60})")
  [void](Add-FastCell $costsDoc $rowT $totR "V" "" "formula" ('IF(OR(C' + $ctrlG + '>0,C' + $ctrlS + '>0),"Show","Hide")') "str")
  Insert-RowInOrder $costsDoc $cNsm $rowT $totR

  $custGLSqrefs += "C${r1}:C${r60}"
  $custQtySqrefs += "E${r1}:E${r60}"
  $custSprSqrefs += "K${r1}:K${r60}"
  $custEscSqrefs += "L${r1}:L${r60}"
  $custYnSqrefs += "M${r1}:M${r60}"
  $custFundSqrefs += "R${r1}:R${r60}"
}

# Clean old custom-section DVs and rebuild cleanly (NO L_CustStage DV since Col B is formula-driven)
$dvsEl = $costsDoc.SelectSingleNode("//m:dataValidations", $cNsm)
foreach ($dv in @($dvsEl.SelectNodes("m:dataValidation", $cNsm))) {
  $sq = $dv.GetAttribute("sqref")
  $f1 = $dv.SelectSingleNode("m:formula1", $cNsm)
  if ($null -ne $f1 -and $f1.InnerText -eq "L_CustStage") { [void]$dvsEl.RemoveChild($dv); continue }
  if ($sq -match '^G1574 ' -or $sq -match '^C1575 ' -or $sq -match '^[EKLM R]1577:' -or $sq -match '^E1577:' -or $sq -match '^K1577:' -or $sq -match '^L1577:' -or $sq -match '^M1577:' -or $sq -match '^R1577:') {
    [void]$dvsEl.RemoveChild($dv); continue
  }
  if ($null -ne $f1 -and $f1.InnerText -eq "L_GL") {
    $cleaned = ($sq -split '\s+' | Where-Object { $_ -notmatch 'C1577:|C1622:|C1667:' }) -join " "
    $dv.SetAttribute("sqref", ($cleaned + " " + ($custGLSqrefs -join " ")))
  }
}
$dvsEl.SetAttribute("count", [string]$dvsEl.SelectNodes("m:dataValidation", $cNsm).Count)

Add-DV $costsDoc $cNsm "list" ($custQtySqrefs -join " ") '"Fixed,Per Lot"'
Add-DV $costsDoc $cNsm "list" ($custSprSqrefs -join " ") '"M,Q,A,S"'
Add-DV $costsDoc $cNsm "list" ($custEscSqrefs -join " ") '"N,S,R"'
Add-DV $costsDoc $cNsm "list" ($custYnSqrefs -join " ") "L_YN"
Add-DV $costsDoc $cNsm "list" ($custFundSqrefs -join " ") "L_StageL"
Add-DV $costsDoc $cNsm "list" ($custBasisSqrefs -join " ") '"Ex GST,Inc GST"'
Add-DV $costsDoc $cNsm "whole" "C1575:C1576 C1641:C1642 C1707:C1708" "0"

Set-CellText $costsDoc $cNsm 1 "V" "v45"
Sort-WorksheetChildren $costsDoc
Write-Output "Rebuilt Custom Cost Sections 10..12 (10 Global + 50 Per-Stage each, rows 1574..1770) and bumped Costs!V1 -> v45."

# ==============================================================================
# 5. CALC: Rebuild rows 1930..2113 (180 lines + 3 subtotals + 1 grand total)
# ==============================================================================
$calcDoc = Load-XmlFromZip $srcZip $sheetPath["Calc"]
$kNsm = New-Object System.Xml.XmlNamespaceManager($calcDoc.NameTable)
$kNsm.AddNamespace("m", $NS_M)

Remove-RowsInRange $calcDoc $kNsm 1930 2120
$calcSd = $calcDoc.SelectSingleNode("//m:sheetData", $kNsm)

# Precompute column letters for 11..250 (K..IP)
$mCols = @()
for ($ci = 11; $ci -le 250; $ci++) { $mCols += (Idx-ToCol $ci) }

for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $cR1 = $custBases[$k] + 4
  $calcBase = $custCalcStarts[$k]
  for ($i = 0; $i -lt 60; $i++) {
    $cr = $calcBase + $i
    $sr = $cR1 + $i
    $row = $calcDoc.CreateElement("row", $NS_M)
    $row.SetAttribute("r", [string]$cr)
    [void](Add-FastCell $calcDoc $row $cr "A" "" "formula" ('IF(AND(N(D' + $cr + ')=0,Costs!$R$' + $sr + '<>""),IFERROR(MATCH(Costs!$R$' + $sr + ',StgName,0),0),0)'))
    [void](Add-FastCell $calcDoc $row $cr "B" "34" "text" ("CUST" + $kn))
    [void](Add-FastCell $calcDoc $row $cr "C" "76" "formula" ('IF(Costs!T' + $sr + '<0,"",Costs!D' + $sr + ')') "str")
    [void](Add-FastCell $calcDoc $row $cr "D" "78" "formula" "Costs!T$sr")
    [void](Add-FastCell $calcDoc $row $cr "E" "124" "formula" "Costs!H$sr")
    [void](Add-FastCell $calcDoc $row $cr "F" "77" "formula" "IFERROR(MAX(1,N(Costs!I$sr)),1)")
    [void](Add-FastCell $calcDoc $row $cr "G" "77" "formula" "IFERROR(MAX(1,N(Costs!J$sr)),1)")
    [void](Add-FastCell $calcDoc $row $cr "H" "78" "formula" ('IF(OR(Costs!K' + $sr + '="Y",Costs!K' + $sr + '="S"),"S",IF(Costs!K' + $sr + '="Q","Q",IF(Costs!K' + $sr + '="A","A","M")))&IF(Costs!L' + $sr + '="S","S",IF(OR(Costs!L' + $sr + '="Y",Costs!L' + $sr + '="R"),"R","N"))') "str")
    [void](Add-FastCell $calcDoc $row $cr "I" "115" "formula" "SUM(K${cr}:IP${cr})")
    [void](Add-FastCell $calcDoc $row $cr "J" "" "formula" ('Costs!S' + $sr + '&""') "str")
    foreach ($col in $mCols) {
      $mf = 'IF(AND(' + $col + '$3>=$F' + $cr + ',' + $col + '$3<$F' + $cr + '+$G' + $cr + '),$E' + $cr + '*IF(LEFT($H' + $cr + ',1)="S",(COS(PI()*(' + $col + '$3-$F' + $cr + ')/$G' + $cr + ')-COS(PI()*(' + $col + '$3-$F' + $cr + '+1)/$G' + $cr + '))/2,IF(LEFT($H' + $cr + ',1)="Q",IF(MOD(' + $col + '$3-$F' + $cr + ',3)=0,1/(INT(($G' + $cr + '-1)/3)+1),0),IF(LEFT($H' + $cr + ',1)="A",IF(MOD(' + $col + '$3-$F' + $cr + ',12)=0,1/(INT(($G' + $cr + '-1)/12)+1),0),1/$G' + $cr + ')))*IF(RIGHT($H' + $cr + ',1)="R",' + $col + '$1870,IF(RIGHT($H' + $cr + ',1)="S",INDEX($K$1870:$IP$1870,1,MIN(240,MAX(1,$F' + $cr + '))),1)),0)'
      [void](Add-FastCell $calcDoc $row $cr $col "116" "formula" $mf)
    }
    [void]$calcSd.AppendChild($row)
  }
}

# Subtotal rows 2110..2112 & Grand Total 2113
for ($k = 0; $k -lt 3; $k++) {
  $subR = $custSubRows[$k]
  $cs1 = $custCalcStarts[$k]; $cs2 = $cs1 + 59
  $subRow = $calcDoc.CreateElement("row", $NS_M)
  $subRow.SetAttribute("r", [string]$subR)
  [void](Add-FastCell $calcDoc $subRow $subR "C" "76" "text" ("Custom Section " + ($k + 1) + " Subtotal"))
  [void](Add-FastCell $calcDoc $subRow $subR "I" "115" "formula" "SUM(K${subR}:IP${subR})")
  foreach ($col in $mCols) {
    [void](Add-FastCell $calcDoc $subRow $subR $col "130" "formula" "SUM(${col}${cs1}:${col}${cs2})")
  }
  [void]$calcSd.AppendChild($subRow)
}
$totRow = $calcDoc.CreateElement("row", $NS_M)
$totRow.SetAttribute("r", [string]$custTotCalc)
[void](Add-FastCell $calcDoc $totRow $custTotCalc "C" "76" "text" "Total Custom Cost Sections")
[void](Add-FastCell $calcDoc $totRow $custTotCalc "I" "115" "formula" "SUM(K2113:IP2113)")
foreach ($col in $mCols) {
  [void](Add-FastCell $calcDoc $totRow $custTotCalc $col "130" "formula" "SUM(${col}2110:${col}2112)")
}
[void]$calcSd.AppendChild($totRow)

# Update Calc R1099 (2053 -> 2113)
foreach ($f in $calcDoc.SelectNodes("//m:sheetData/m:row[@r='1099']/m:c/m:f[@t='shared' and @ref]", $kNsm)) {
  if ($f.InnerText -match '2053$') { $f.InnerText = ($f.InnerText -replace '2053$', '2113') }
}
# Update Calc R1103..1153 (2049 -> 2109) - SKIP col I vertical SUM master!
for ($sr = 1103; $sr -le 1153; $sr++) {
  foreach ($f in $calcDoc.SelectNodes("//m:sheetData/m:row[@r='$sr']/m:c/m:f[@t='shared' and @ref]", $kNsm)) {
    $mc = $f.ParentNode.GetAttribute("r") -replace '\d+', ''
    if ($mc -eq "I") { continue }
    $f.InnerText = $f.InnerText.Replace('$D$2049', '$D$2109').Replace('$2049)', '$2109)')
  }
}
# Update Calc I1154 & I1156
Set-CellFormula $calcDoc $kNsm 1154 "I" "ROUND(SUM(I1103:I1153)-SUM(I1162:I1167)-I1616-I2113,0)" "116"
$f1156 = $calcDoc.SelectSingleNode("//m:c[@r='I1156']/m:f", $kNsm)
if ($null -ne $f1156) {
  $f1156.InnerText = $f1156.InnerText.Replace('U1577:U1616', 'U1578:U1637').Replace('U1622:U1661', 'U1644:U1703').Replace('U1667:U1706', 'U1710:U1769')
}
Sort-WorksheetChildren $calcDoc
Write-Output "Rebuilt Calc rows 1930..2113 (180 lines + 3 subtotals + grand total) and updated rollups."

# ==============================================================================
# 6. GL CODES & CASHFLOW
# ==============================================================================
$glDoc = Load-XmlFromZip $srcZip $sheetPath["GL Codes"]
$glNsm = New-Object System.Xml.XmlNamespaceManager($glDoc.NameTable)
$glNsm.AddNamespace("m", $NS_M)
$glUpd = 0
foreach ($f in $glDoc.SelectNodes("//m:f", $glNsm)) {
  if ($f.InnerText -match '\$[CO]\$1577:\$[CO]\$1706') {
    $f.InnerText = [regex]::Replace($f.InnerText, '(\$[CO]\$)1577:(\$[CO]\$)1706', '${1}1578:${2}1769')
    $glUpd++
  }
}
Sort-WorksheetChildren $glDoc
Write-Output "Updated $glUpd GL Codes formula ranges -> `$1578:`$1769."

$cfDoc = Load-XmlFromZip $srcZip $sheetPath["Cashflow"]
$cfNsm = New-Object System.Xml.XmlNamespaceManager($cfDoc.NameTable)
$cfNsm.AddNamespace("m", $NS_M)
for ($k = 0; $k -lt 3; $k++) {
  $cfRow = 141 + $k
  $c1 = $custCalcStarts[$k]
  $c2 = $c1 + 59
  $subR = $custSubRows[$k]
  Set-CellFormula $cfDoc $cfNsm $cfRow "C" ("In_CustName" + ($k + 1)) "10" "str"
  Set-CellFormula $cfDoc $cfNsm $cfRow "I" ("SUM(K${cfRow}:IP${cfRow})") "139"
  foreach ($col in $mCols) {
    Set-CellFormula $cfDoc $cfNsm $cfRow $col ("IF(CF_StgIdx=-99,-Calc!${col}${subR},-SUMIF(Calc!`$D`$${c1}:`$D`$${c2},CF_StgIdx,Calc!${col}`$${c1}:${col}`$${c2}))") "140"
  }
}
Sort-WorksheetChildren $cfDoc
Write-Output "Updated Cashflow rows 141..143 to pull Calc 2110..2112 and 1930..2109."

# ==============================================================================
# 7. STANDARD FEES: Rebuild 3 hidden blocks (10 Global + 50 Per-Stage each)
# ==============================================================================
$sfDoc = Load-XmlFromZip $srcZip $sheetPath["Standard Fees"]
$sfNsm = New-Object System.Xml.XmlNamespaceManager($sfDoc.NameTable)
$sfNsm.AddNamespace("m", $NS_M)
Remove-RowsInRange $sfDoc $sfNsm 815 1030
$sfBases = @(815, 884, 953)
$sfHeaders = @{
  B="Description"; C="Qty Basis"; D="Qty"; E="Unit Rate ($)"; F="Total ($)";
  G="Spread (M/Q/A/S)"; H="Escalate (N/S/R)"; I="GL code"; J="Notes"
}
for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1
  $sb = $sfBases[$k]
  $rB = $sfDoc.CreateElement("row", $NS_M)
  $rB.SetAttribute("r", [string]$sb); $rB.SetAttribute("ht", "17"); $rB.SetAttribute("customHeight", "1"); $rB.SetAttribute("hidden", "1")
  [void](Add-FastCell $sfDoc $rB $sb "B" "45" "formula" ("In_CustName" + $kn) "str")
  foreach ($col in @("C","D","E","F","G","H","I","J")) { [void](Add-FastCell $sfDoc $rB $sb $col "45") }
  Insert-RowInOrder $sfDoc $sfNsm $rB $sb

  $rCG = $sfDoc.CreateElement("row", $NS_M)
  $rCG.SetAttribute("r", [string]($sb + 1)); $rCG.SetAttribute("ht", "15"); $rCG.SetAttribute("customHeight", "1"); $rCG.SetAttribute("hidden", "1")
  [void](Add-FastCell $sfDoc $rCG ($sb + 1) "B" "15" "text" "Global rows (0-10)")
  [void](Add-FastCell $sfDoc $rCG ($sb + 1) "F" "38" "num" "0")
  Insert-RowInOrder $sfDoc $sfNsm $rCG ($sb + 1)

  $rCS = $sfDoc.CreateElement("row", $NS_M)
  $rCS.SetAttribute("r", [string]($sb + 2)); $rCS.SetAttribute("ht", "15"); $rCS.SetAttribute("customHeight", "1"); $rCS.SetAttribute("hidden", "1")
  [void](Add-FastCell $sfDoc $rCS ($sb + 2) "B" "15" "text" "Per-stage rows (0-50)")
  [void](Add-FastCell $sfDoc $rCS ($sb + 2) "F" "38" "num" "0")
  Insert-RowInOrder $sfDoc $sfNsm $rCS ($sb + 2)

  $rH = $sfDoc.CreateElement("row", $NS_M)
  $rH.SetAttribute("r", [string]($sb + 3)); $rH.SetAttribute("ht", "30"); $rH.SetAttribute("customHeight", "1"); $rH.SetAttribute("hidden", "1")
  foreach ($col in @("B","C","D","E","F","G","H","I","J")) {
    $st = if ($col -eq "J") { "632" } else { "40" }
    [void](Add-FastCell $sfDoc $rH ($sb + 3) $col $st "text" $sfHeaders[$col])
  }
  Insert-RowInOrder $sfDoc $sfNsm $rH ($sb + 3)

  for ($i = 0; $i -lt 60; $i++) {
    $rn = $sb + 4 + $i
    $isG = ($i -lt 10)
    $slot = if ($isG) { $i + 1 } else { $i - 9 }
    $ctrlRef = if ($isG) { "`$F`$$($sb + 1)" } else { "`$F`$$($sb + 2)" }
    $rw = $sfDoc.CreateElement("row", $NS_M)
    $rw.SetAttribute("r", [string]$rn); $rw.SetAttribute("ht", "15"); $rw.SetAttribute("customHeight", "1"); $rw.SetAttribute("hidden", "1")
    [void](Add-FastCell $sfDoc $rw $rn "B" "43")
    [void](Add-FastCell $sfDoc $rw $rn "C" "48" "text" "Fixed")
    [void](Add-FastCell $sfDoc $rw $rn "D" "138")
    [void](Add-FastCell $sfDoc $rw $rn "E" "122")
    [void](Add-FastCell $sfDoc $rw $rn "F" "116" "formula" "IF(B$rn=`"`",0,IF(C$rn=`"Per Lot`",Rev_TotLots,IF(D$rn=`"`",1,N(D$rn)))*N(E$rn))")
    [void](Add-FastCell $sfDoc $rw $rn "G" "48" "text" "M")
    [void](Add-FastCell $sfDoc $rw $rn "H" "48" "text" "R")
    [void](Add-FastCell $sfDoc $rw $rn "I" "43")
    [void](Add-FastCell $sfDoc $rw $rn "J" "633")
    [void](Add-FastCell $sfDoc $rw $rn "K" "" "formula" "IF($slot<=$ctrlRef,`"Show`",`"Hide`")" "str")
    Insert-RowInOrder $sfDoc $sfNsm $rw $rn
  }
}
Sort-WorksheetChildren $sfDoc
Write-Output "Rebuilt Standard Fees Custom blocks (rows 815..1016)."

# ==============================================================================
# 8. SUMMARY: Separate Custom 1..3 rows AFTER Land Holding, shift +2, compact footnotes & margins
# ==============================================================================
$sumDoc = Load-XmlFromZip $srcZip $sheetPath["Summary"]
$sumNsm = New-Object System.Xml.XmlNamespaceManager($sumDoc.NameTable)
$sumNsm.AddNamespace("m", $NS_M)
$sumSd = $sumDoc.SelectSingleNode("//m:sheetData", $sumNsm)

# Capture footnote text from C82:C88 before modifying rows
$footnotes = @()
for ($fr = 82; $fr -le 88; $fr++) {
  $fc = $sumSd.SelectSingleNode("m:row[@r='$fr']/m:c[@r='C$fr']", $sumNsm)
  if ($null -ne $fc) {
    $footnotes += $fc.CloneNode($true)
  }
}

# Remove existing rows 29..38 and replace with clean explicit rows 29..40 AFTER capturing 39..62
$shiftedRows = @()
foreach ($oldRn in 39..62) {
  $rNode = $sumSd.SelectSingleNode("m:row[@r='$oldRn']", $sumNsm)
  if ($null -ne $rNode) { $shiftedRows += @{ oldRn = $oldRn; node = $rNode.CloneNode($true) } }
}

Remove-RowsInRange $sumDoc $sumNsm 29 89

# Convert I27:K28 shared formula masters (ref=I27:I38 etc.) to explicit formulas so no overlap with rebuilt rows 29..38
Set-CellFormula $sumDoc $sumNsm 27 "I" "IF(Rev_TotLots=0,0,H27/Rev_TotLots)" "116"
Set-CellFormula $sumDoc $sumNsm 27 "J" "IF(In_Site=0,0,H27/In_Site)" "116"
Set-CellFormula $sumDoc $sumNsm 27 "K" "IF(Sum_TC=0,0,H27/Sum_TC)" "19"
Set-CellFormula $sumDoc $sumNsm 28 "I" "IF(Rev_TotLots=0,0,H28/Rev_TotLots)" "116"
Set-CellFormula $sumDoc $sumNsm 28 "J" "IF(In_Site=0,0,H28/In_Site)" "116"
Set-CellFormula $sumDoc $sumNsm 28 "K" "IF(Sum_TC=0,0,H28/Sum_TC)" "19"

# Rebuild Cost Rows 29..40 explicitly (no shared-formula breakage)
$costDefs = @(
  @{ r=29; lbl="Professional Fees";         h="Calc!I1093";  hid="0" },
  @{ r=30; lbl="Civil & Landscaping";       h="Calc!I1094";  hid="0" },
  @{ r=31; lbl="Contingency";               h="Calc!I1095";  hid="0" },
  @{ r=32; lbl="Statutory Fees";            h="Calc!I1096";  hid="0" },
  @{ r=33; lbl="Marketing & Selling Costs"; h="Calc!I1097";  hid="0" },
  @{ r=34; lbl="Land Holding Costs";        h="Calc!I1098";  hid="0" },
  @{ r=35; fLbl="In_CustName1";             h="Calc!I2110";  hid="1" },
  @{ r=36; fLbl="In_CustName2";             h="Calc!I2111";  hid="1" },
  @{ r=37; fLbl="In_CustName3";             h="Calc!I2112";  hid="1" },
  @{ r=38; lbl="Finance Charges (fees)";    h="Funding!E16"; hid="0" },
  @{ r=39; lbl="Interest Expense";          h="Funding!E15"; hid="0" }
)
foreach ($cd in $costDefs) {
  $rn = $cd.r
  $row = $sumDoc.CreateElement("row", $NS_M)
  $row.SetAttribute("r", [string]$rn)
  $row.SetAttribute("ht", "17.5")
  $row.SetAttribute("customHeight", "1")
  if ($cd.hid -eq "1") { $row.SetAttribute("hidden", "1") }
  if ($cd.ContainsKey("fLbl")) {
    [void](Add-FastCell $sumDoc $row $rn "D" "10" "formula" $cd.fLbl "str")
  } else {
    [void](Add-FastCell $sumDoc $row $rn "D" "10" "text" $cd.lbl)
  }
  [void](Add-FastCell $sumDoc $row $rn "H" "116" "formula" $cd.h)
  [void](Add-FastCell $sumDoc $row $rn "I" "116" "formula" "IF(Rev_TotLots=0,0,H$rn/Rev_TotLots)")
  [void](Add-FastCell $sumDoc $row $rn "J" "116" "formula" "IF(In_Site=0,0,H$rn/In_Site)")
  [void](Add-FastCell $sumDoc $row $rn "K" "19"  "formula" "IF(Sum_TC=0,0,H$rn/Sum_TC)")
  [void]$sumSd.AppendChild($row)
}
# Row 40: TOTAL COSTS (exc. selling costs) — include E40:G40 with s=24 for continuous double bottom rule
$r40 = $sumDoc.CreateElement("row", $NS_M)
$r40.SetAttribute("r", "40"); $r40.SetAttribute("ht", "18"); $r40.SetAttribute("customHeight", "1")
[void](Add-FastCell $sumDoc $r40 40 "D" "23"  "text"    "TOTAL COSTS (exc. selling costs)")
[void](Add-FastCell $sumDoc $r40 40 "E" "24")
[void](Add-FastCell $sumDoc $r40 40 "F" "24")
[void](Add-FastCell $sumDoc $r40 40 "G" "24")
[void](Add-FastCell $sumDoc $r40 40 "H" "119" "formula" "SUM(H27:H39)")
[void](Add-FastCell $sumDoc $r40 40 "I" "119" "formula" "IF(Rev_TotLots=0,0,H40/Rev_TotLots)")
[void](Add-FastCell $sumDoc $r40 40 "J" "119" "formula" "IF(In_Site=0,0,H40/In_Site)")
[void](Add-FastCell $sumDoc $r40 40 "K" "25"  "formula" "IF(Sum_TC=0,0,H40/Sum_TC)")
[void]$sumSd.AppendChild($r40)

# Re-insert shifted rows 39..62 at 41..64 and remap internal cell refs!
$sumInternalMap = @{
  "41"="43"; "43"="45"; "49"="51"; "50"="52"; "51"="53"; "52"="54"; "57"="59"; "59"="61"
}
foreach ($sr in $shiftedRows) {
  $oldRn = $sr.oldRn
  $newRn = $oldRn + 2
  $node = $sr.node
  $node.SetAttribute("r", [string]$newRn)
  foreach ($c in $node.SelectNodes("m:c", $sumNsm)) {
    $oldAddr = $c.GetAttribute("r")
    $colL = $oldAddr -replace '\d+', ''
    $c.SetAttribute("r", "$colL$newRn")
    $fEl = $c.SelectSingleNode("m:f", $sumNsm)
    if ($null -ne $fEl -and $fEl.InnerText -ne "") {
      $ft = $fEl.InnerText
      # Remap exact local row references inside shifted rows (E/G/H/I/J of rows 41,43,49,50,51,52,57,59)
      $ft = [regex]::Replace($ft, '(?<![A-Za-z0-9_!])(\$?[A-Z]+\$?)(\d+)\b', {
        param($m)
        $prefix = $m.Groups[1].Value
        $rn = $m.Groups[2].Value
        if ($sumInternalMap.ContainsKey($rn)) {
          # Skip if preceded by sheet name (already handled by lookbehind for '!')
          return $prefix + $sumInternalMap[$rn]
        }
        return $m.Value
      })
      $fEl.InnerText = $ft
    }
  }
  [void]$sumSd.AppendChild($node)
}

# Add spacer + chart rows 65..77 (compact 10-row chart occupies 66..75)
for ($rn = 65; $rn -le 77; $rn++) {
  $sp = $sumDoc.CreateElement("row", $NS_M)
  $sp.SetAttribute("r", [string]$rn)
  $sp.SetAttribute("ht", $(if ($rn -eq 65 -or $rn -eq 77) { "8" } else { "14.5" }))
  $sp.SetAttribute("customHeight", "1")
  [void]$sumSd.AppendChild($sp)
}

# Place Footnotes 1..7 at rows 78..84
for ($fi = 0; $fi -lt $footnotes.Count; $fi++) {
  $fr = 78 + $fi
  $fnRow = $sumDoc.CreateElement("row", $NS_M)
  $fnRow.SetAttribute("r", [string]$fr)
  $fnRow.SetAttribute("ht", "12.5")
  $fnRow.SetAttribute("customHeight", "1")
  $fc = $footnotes[$fi]
  $fc.SetAttribute("r", "C$fr")
  [void]$fnRow.AppendChild($fc)
  [void]$sumSd.AppendChild($fnRow)
}

# Update Summary mergeCells (C46:K46 -> C48:K48, D54:K54 -> D56:K56)
$mcEl = $sumDoc.SelectSingleNode("//m:mergeCells", $sumNsm)
foreach ($mc in $mcEl.SelectNodes("m:mergeCell", $sumNsm)) {
  $ref = $mc.GetAttribute("ref")
  if ($ref -eq "C46:K46") { $mc.SetAttribute("ref", "C48:K48") }
  elseif ($ref -eq "D54:K54") { $mc.SetAttribute("ref", "D56:K56") }
}

# Update Summary tight portrait print setup & footer
Set-PrintSetup $sumDoc $sumNsm "portrait" "1" "1" "0.2" "0.2" "0.25" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $sumDoc
Write-Output "Restructured Summary (Custom 1..3 at R35..R37, TOTAL COSTS at R40, KPIs +2, Footnotes at C78:C84, tight margins)."

# ==============================================================================
# 9. CROSS-SHEET Summary! REFS: Chart, JV Waterfall, Stage Summary, Sensitivity
# ==============================================================================
$chartDoc = Load-XmlFromZip $srcZip $sheetPath["Chart"]
$chNsm = New-Object System.Xml.XmlNamespaceManager($chartDoc.NameTable)
$chNsm.AddNamespace("m", $NS_M)
$cw7 = $chartDoc.SelectSingleNode("//m:c[@r='W7']/m:f", $chNsm)
if ($null -ne $cw7) { $cw7.InnerText = $cw7.InnerText.Replace("Summary!H41", "Summary!H43") }
Set-PrintSetup $chartDoc $chNsm "landscape" "1" "1" "0.25" "0.25" "0.3" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $chartDoc
Write-Output "Updated Chart!W7 -> Summary!H43 and Chart print setup."

$jvDoc = Load-XmlFromZip $srcZip $sheetPath["JV Waterfall"]
$jvNsm = New-Object System.Xml.XmlNamespaceManager($jvDoc.NameTable)
$jvNsm.AddNamespace("m", $NS_M)
$jvd9 = $jvDoc.SelectSingleNode("//m:c[@r='D9']/m:f", $jvNsm)
if ($null -ne $jvd9) { $jvd9.InnerText = $jvd9.InnerText.Replace("Summary!H38", "Summary!H40") }
Sort-WorksheetChildren $jvDoc
Write-Output "Updated JV Waterfall!D9 -> Summary!H40."

$ssDoc = Load-XmlFromZip $srcZip $sheetPath["Stage Summary"]
$ssNsm = New-Object System.Xml.XmlNamespaceManager($ssDoc.NameTable)
$ssNsm.AddNamespace("m", $NS_M)
Set-CellFormula $ssDoc $ssNsm 21 "H" "-(Summary!H27+Summary!H28)" "720"
Set-CellFormula $ssDoc $ssNsm 22 "H" "-((Summary!H40-Summary!H27-Summary!H28-Summary!H38-Summary!H39)-H18)" "200"
Set-CellFormula $ssDoc $ssNsm 23 "I" "-((Summary!H38+Summary!H39)-I18)" "720"
Set-CellFormula $ssDoc $ssNsm 24 "F" ('IF(ABS(J24-Summary!H43)<1,"RECONCILED ' + $CHECK + '","CHECK DIFF")') "214" "str"
$ssB26t = $ssDoc.SelectSingleNode("//m:c[@r='B26']/m:is/m:t", $ssNsm)
if ($null -ne $ssB26t) { $ssB26t.InnerText = $ssB26t.InnerText.Replace("Summary!H41", "Summary!H43") }
Set-PrintSetup $ssDoc $ssNsm "landscape" "1" "1" "0.25" "0.25" "0.3" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $ssDoc
Write-Output "Updated Stage Summary H21/H22/I23/F24 and print setup."

# Sensitivity: exact remap of Summary!$H$NN refs
$sensDoc = Load-XmlFromZip $srcZip $sheetPath["Sensitivity"]
$snNsm = New-Object System.Xml.XmlNamespaceManager($sensDoc.NameTable)
$snNsm.AddNamespace("m", $NS_M)
$sensMap = @{
  "30"="29"; "31"="30"; "32"="31"; "33"="32"; "34"="33"; "35"="34";
  "36"="38"; "37"="39"; "38"="40"
}
$snUpd = 0
foreach ($f in $sensDoc.SelectNodes("//m:f", $snNsm)) {
  if ($f.InnerText -match 'Summary!') {
    $t = $f.InnerText
    $addr = $f.ParentNode.GetAttribute("r")
    if ($addr -match '^[EFG]12$') {
      # E12:G12: drop +Summary!$H$29 from Land, add +SUM(Summary!$H$35:$H$37) to Other Non-Land Costs
      $t = $t.Replace('(Summary!$H$27+Summary!$H$28+Summary!$H$29)', '(Summary!$H$27+Summary!$H$28)')
      $t = Update-SummaryRowRefs $t $sensMap
      $t = $t.Replace('(Summary!$H$29+Summary!$H$32+Summary!$H$33+Summary!$H$34)', '(Summary!$H$29+Summary!$H$32+Summary!$H$33+Summary!$H$34+SUM(Summary!$H$35:$H$37))')
    } else {
      # Drop -Summary!$H$29 from non-land subtraction so Custom Cost Sections stay included in non-land costs
      $t = $t.Replace('-Summary!$H$27-Summary!$H$28-Summary!$H$29', '-Summary!$H$27-Summary!$H$28')
      $t = Update-SummaryRowRefs $t $sensMap
    }
    if ($t -ne $f.InnerText) { $f.InnerText = $t; $snUpd++ }
  }
}
Set-PrintSetup $sensDoc $snNsm "landscape" "1" "1" "0.25" "0.25" "0.3" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
# Update prose Summary! cell references in J8 and J13
$cJ8 = $sensDoc.SelectSingleNode("//m:c[@r='J8']", $snNsm)
if ($null -ne $cJ8) {
  while ($cJ8.HasChildNodes) { [void]$cJ8.RemoveChild($cJ8.FirstChild) }
  $cJ8.SetAttribute("t", "inlineStr")
  $is8 = $sensDoc.CreateElement("is", $NS_M); $t8 = $sensDoc.CreateElement("t", $NS_M)
  $t8.InnerText = "Applies to Civil & Landscaping + Contingency (Summary!H30:H31)"
  [void]$is8.AppendChild($t8); [void]$cJ8.AppendChild($is8)
}
$cJ13 = $sensDoc.SelectSingleNode("//m:c[@r='J13']", $snNsm)
if ($null -ne $cJ13) {
  while ($cJ13.HasChildNodes) { [void]$cJ13.RemoveChild($cJ13.FirstChild) }
  $cJ13.SetAttribute("t", "inlineStr")
  $is13 = $sensDoc.CreateElement("is", $NS_M); $t13 = $sensDoc.CreateElement("t", $NS_M)
  $t13.InnerText = "Reconciles exactly to Summary!H43 at 0% base"
  [void]$is13.AppendChild($t13); [void]$cJ13.AppendChild($is13)
}
Sort-WorksheetChildren $sensDoc
Write-Output "Updated $snUpd Sensitivity Summary! formulas and print setup."

# Print setup on Cost Report & Loans
$crDoc = Load-XmlFromZip $srcZip $sheetPath["Cost Report"]
$crNsm = New-Object System.Xml.XmlNamespaceManager($crDoc.NameTable)
$crNsm.AddNamespace("m", $NS_M)
Set-PrintSetup $crDoc $crNsm "landscape" "1" "0" "0.25" "0.25" "0.3" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $crDoc

$lnDoc = Load-XmlFromZip $srcZip $sheetPath["Loans"]
$lnNsm = New-Object System.Xml.XmlNamespaceManager($lnDoc.NameTable)
$lnNsm.AddNamespace("m", $NS_M)
Set-PrintSetup $lnDoc $lnNsm "landscape" "1" "0" "0.25" "0.25" "0.3" "0.35" "0.12" "0.15" "&L&8xFEASO v45  |  &F&R&8Page &P of &N"
Sort-WorksheetChildren $lnDoc

# User Guide version stamp
$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
$ugNsm = New-Object System.Xml.XmlNamespaceManager($ugDoc.NameTable)
$ugNsm.AddNamespace("m", $NS_M)
Set-CellText $ugDoc $ugNsm 2 "H" "v45  |  xFEASO"
Sort-WorksheetChildren $ugDoc

# ==============================================================================
# 10. WORKBOOK DEFINED NAMES
# ==============================================================================
Upsert-DefinedName $wbDoc $wbNsm "Sum_TC" "Summary!`$H`$40"
Upsert-DefinedName $wbDoc $wbNsm "Hide_Inputs" "Costs!`$V`$2:`$V`$1772"
Upsert-DefinedName $wbDoc $wbNsm "Cust_ActiveCnt" "Costs!`$Y`$1574"
Remove-DefinedName $wbDoc $wbNsm "L_CustStage"
for ($k = 0; $k -lt 3; $k++) {
  $kn = $k + 1; $b = $custBases[$k]
  Upsert-DefinedName $wbDoc $wbNsm "In_CustName$kn" "Costs!`$D`$$b"
  Upsert-DefinedName $wbDoc $wbNsm "Sel_CUST$kn" "Costs!`$C`$$($b+1)"
  Upsert-DefinedName $wbDoc $wbNsm "Sel_CUST${kn}_R" "Costs!`$C`$$($b+2)"
  Upsert-DefinedName $wbDoc $wbNsm "In_GSTBasis_CUST$kn" "Costs!`$G`$$b"
}
# Update Summary Print_Area -> $B$1:$L$85
Upsert-DefinedName $wbDoc $wbNsm "_xlnm.Print_Area" "Summary!`$B`$1:`$L`$85" $sheetIdx["Summary"]

# ==============================================================================
# 11. WRITE OUTPUT ZIP
# ==============================================================================
$overrides = @{}
$overrides["xl/workbook.xml"]             = Get-XmlBytes $wbDoc
$overrides["xl/styles.xml"]               = Get-XmlBytes $stDoc
$overrides["xl/charts/chart2.xml"]        = Get-XmlBytes $c2Doc
$overrides["xl/drawings/drawing1.xml"]    = Get-XmlBytes $d1Doc
$overrides[$sheetPath["Costs"]]           = Get-XmlBytes $costsDoc
$overrides[$sheetPath["Calc"]]            = Get-XmlBytes $calcDoc
$overrides[$sheetPath["GL Codes"]]        = Get-XmlBytes $glDoc
$overrides[$sheetPath["Cashflow"]]        = Get-XmlBytes $cfDoc
$overrides[$sheetPath["Standard Fees"]]   = Get-XmlBytes $sfDoc
$overrides[$sheetPath["Summary"]]         = Get-XmlBytes $sumDoc
$overrides[$sheetPath["Chart"]]           = Get-XmlBytes $chartDoc
$overrides[$sheetPath["JV Waterfall"]]    = Get-XmlBytes $jvDoc
$overrides[$sheetPath["Stage Summary"]]   = Get-XmlBytes $ssDoc
$overrides[$sheetPath["Sensitivity"]]     = Get-XmlBytes $sensDoc
$overrides[$sheetPath["Cost Report"]]     = Get-XmlBytes $crDoc
$overrides[$sheetPath["Loans"]]           = Get-XmlBytes $lnDoc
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
