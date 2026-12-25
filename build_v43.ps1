param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v42.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v43.xlsx"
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

function Ensure-Row([xml]$doc, [int]$rn, [string]$height = "") {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $row = $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
  if ($null -eq $row) {
    $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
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
  return $row
}

function Ensure-Cell([xml]$doc, [int]$rn, [string]$colL, [string]$styleIdx = "") {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $row = Ensure-Row $doc $rn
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

function Set-CellNum([xml]$doc, [int]$rn, [string]$colL, [string]$numStr, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $vEl = $doc.CreateElement("v", $NS_M)
  $vEl.InnerText = $numStr
  [void]$c.AppendChild($vEl)
}

function Set-CellFormula([xml]$doc, [int]$rn, [string]$colL, [string]$formula, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
}

function Ensure-Merge([xml]$doc, [string]$ref) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $mc = $doc.SelectSingleNode("//m:mergeCells", $nsm)
  if ($null -eq $mc) {
    $mc = $doc.CreateElement("mergeCells", $NS_M)
    [void]$doc.DocumentElement.AppendChild($mc)
  }
  $ex = $mc.SelectSingleNode("m:mergeCell[@ref='$ref']", $nsm)
  if ($null -eq $ex) {
    $m = $doc.CreateElement("mergeCell", $NS_M)
    $m.SetAttribute("ref", $ref)
    [void]$mc.AppendChild($m)
    $mc.SetAttribute("count", [string]$mc.SelectNodes("m:mergeCell", $nsm).Count)
  }
}

function Upsert-DefinedName([xml]$wbDoc, [string]$name, [string]$formula) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($wbDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $dns = $wbDoc.SelectSingleNode("//m:definedNames", $nsm)
  $ex = $dns.SelectSingleNode("m:definedName[@name='$name' and not(@localSheetId)]", $nsm)
  if ($null -eq $ex) {
    $ex = $wbDoc.CreateElement("definedName", $NS_M)
    $ex.SetAttribute("name", $name)
    [void]$dns.AppendChild($ex)
  }
  $ex.InnerText = $formula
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

function Add-Font([int]$baseFontId, [string]$size = "", [string]$rgb = "", [string]$italic = "", [string]$bold = "") {
  $fs = $fontsEl.SelectNodes("m:font", $stNsm)
  $nf = $fs[$baseFontId].CloneNode($true)
  if ($size -ne "") {
    $sz = $nf.SelectSingleNode("m:sz", $stNsm)
    if ($null -eq $sz) { $sz = $stDoc.CreateElement("sz", $NS_M); [void]$nf.PrependChild($sz) }
    $sz.SetAttribute("val", $size)
  }
  if ($rgb -ne "") {
    $co = $nf.SelectSingleNode("m:color", $stNsm)
    if ($null -eq $co) { $co = $stDoc.CreateElement("color", $NS_M); [void]$nf.AppendChild($co) }
    $co.RemoveAttribute("theme"); $co.RemoveAttribute("indexed"); $co.RemoveAttribute("tint")
    $co.SetAttribute("rgb", $rgb)
  }
  if ($italic -eq "1") {
    if ($null -eq $nf.SelectSingleNode("m:i", $stNsm)) { [void]$nf.PrependChild($stDoc.CreateElement("i", $NS_M)) }
  } elseif ($italic -eq "0") {
    $ii = $nf.SelectSingleNode("m:i", $stNsm); if ($ii) { [void]$nf.RemoveChild($ii) }
  }
  if ($bold -eq "1") {
    if ($null -eq $nf.SelectSingleNode("m:b", $stNsm)) { [void]$nf.PrependChild($stDoc.CreateElement("b", $NS_M)) }
  } elseif ($bold -eq "0") {
    $bb = $nf.SelectSingleNode("m:b", $stNsm); if ($bb) { [void]$nf.RemoveChild($bb) }
  }
  [void]$fontsEl.AppendChild($nf)
  $id = $fontsEl.SelectNodes("m:font", $stNsm).Count - 1
  $fontsEl.SetAttribute("count", [string]($id + 1))
  return $id
}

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

# 1. Visual polish: soften inner thin grey borders to calm architectural hairline #E2E8F0
$softCount = 0
foreach ($colEl in $stDoc.SelectNodes("//m:borders/m:border/*/m:color[@rgb]", $stNsm)) {
  $rgb = $colEl.GetAttribute("rgb").ToUpperInvariant()
  if ($rgb -in @("FFD0D0D0","FFBFBFBF","FFD9D9D9","FFE0E0E0","FFE7E6E6")) {
    $colEl.SetAttribute("rgb", "FFE2E8F0")
    $softCount++
  }
}
Write-Output "Softened $softCount thin grey border colors -> #E2E8F0"

# Derived styles for v43
$sSetupPct = Clone-Xf 376 @{ numFmtId = 179 } "0"
$sUnlocked = Clone-Xf 376 @{} "0"
$sSumLbl   = Clone-Xf 690 @{ fillId = (Add-SolidFill "FFFFFFFF"); borderId = 115 }
$sSumNote  = Clone-Xf 694 @{ fillId = (Add-SolidFill "FFFFFFFF") }
$sSumCurr  = Clone-Xf 691 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 176; borderId = 115 }
$sSumCurrM = Clone-Xf 692 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 176; borderId = 115 }
$sSumPct2  = Clone-Xf 695 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 166 }
$sSumPct1  = Clone-Xf 695 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 179 }
$sSumBcr   = Clone-Xf 695 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 185 }
$sSumTxt   = Clone-Xf 695 @{ fillId = (Add-SolidFill "FFFFFFFF"); numFmtId = 0 }
$sSumWhite = Clone-Xf 690 @{ fillId = (Add-SolidFill "FFFFFFFF"); borderId = 115 }
$fNote8    = Add-Font 2 "7.5" "FF64748B" "1" "0"
$sFootnote = Clone-Xf 30 @{ fontId = $fNote8; fillId = (Add-SolidFill "FFFFFFFF") }
$fHintEm   = Add-Font 2 "8" "FF107C41" "1" "0"
$sContHint = Clone-Xf 483 @{ fontId = $fHintEm; numFmtId = 0 }
$sFundLbl  = Clone-Xf 30 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "0") }
$sFundPct  = Clone-Xf 2 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "1"); numFmtId = 166 }
$sFundCurr = Clone-Xf 2 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "1"); numFmtId = 176 }
$sFundBcr  = Clone-Xf 2 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "1"); numFmtId = 185 }
$sFundInt  = Clone-Xf 2 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "1"); numFmtId = 1 }
$sFundPct1 = Clone-Xf 2 @{ fontId = (Add-Font 2 "9" "FF1B2420" "0" "1"); numFmtId = 179 }
$sRlvHdr   = Clone-Xf 30 @{ fontId = (Add-Font 2 "10" "FF107C41" "0" "1") }
$sRlvPct   = Clone-Xf 2 @{ numFmtId = 166 } "0"
$sRlvCurr  = Clone-Xf 2 @{ numFmtId = 176 } "0"
$sRlvDt    = Clone-Xf 2 @{ numFmtId = 22 } "0"
$sRlvInt   = Clone-Xf 2 @{ numFmtId = 1 } "0"
$sRlvTxt   = Clone-Xf 30 @{ numFmtId = 0 } "0"

# 2. Workbook Defined Names
Upsert-DefinedName $wbDoc "L_ContMeth" "Lists!`$U`$4:`$U`$9"
Upsert-DefinedName $wbDoc "L_CommAt" "Lists!`$AA`$4:`$AA`$6"
# Expand Summary Print_Area to include shifted chart & footnotes (rows 1..89)
$sumPrint = $wbDoc.SelectSingleNode("//m:definedNames/m:definedName[@name='_xlnm.Print_Area' and @localSheetId='1']", $wbNsm)
if ($null -ne $sumPrint) { $sumPrint.InnerText = "Summary!`$B`$1:`$L`$89" }
Upsert-DefinedName $wbDoc "In_DiscRate" "Setup!`$C`$46"
Upsert-DefinedName $wbDoc "In_TargetIRR" "Setup!`$C`$47"
Upsert-DefinedName $wbDoc "In_RLVIRRBasis" "Setup!`$C`$48"
Upsert-DefinedName $wbDoc "In_ProjNo" "Setup!`$C`$49"
Upsert-DefinedName $wbDoc "In_PrepFor" "Setup!`$C`$50"
Upsert-DefinedName $wbDoc "In_Developer" "Setup!`$C`$51"
Upsert-DefinedName $wbDoc "In_LandOwner" "Setup!`$C`$52"
Upsert-DefinedName $wbDoc "Cont_Inc_Prof" "Costs!`$AA`$251"
Upsert-DefinedName $wbDoc "Cont_Inc_Civ" "Costs!`$AB`$251"
Upsert-DefinedName $wbDoc "Cont_Inc_Stat" "Costs!`$AC`$251"
Upsert-DefinedName $wbDoc "Cont_Inc_Mkt" "Costs!`$AD`$251"
Upsert-DefinedName $wbDoc "Cont_Inc_Hold" "Costs!`$AE`$251"
Upsert-DefinedName $wbDoc "Cont_CivRate" "Costs!`$AF`$251"
Upsert-DefinedName $wbDoc "In_ResiCommPrePct" "Costs!`$AA`$1180"
Upsert-DefinedName $wbDoc "In_SuperCommPrePct" "Costs!`$AA`$1181"
Upsert-DefinedName $wbDoc "RES_ProjIRR" "Funding!`$H`$4"
Upsert-DefinedName $wbDoc "RES_NPV" "Funding!`$H`$5"
Upsert-DefinedName $wbDoc "RES_BCR" "Funding!`$H`$6"
Upsert-DefinedName $wbDoc "RES_BreakevenM" "Funding!`$H`$7"
Upsert-DefinedName $wbDoc "RES_Gearing" "Funding!`$H`$8"
Upsert-DefinedName $wbDoc "RLV_IRR_Ach" "RLV!`$E`$27"
Upsert-DefinedName $wbDoc "RLV_IRR_Value" "RLV!`$E`$28"
Upsert-DefinedName $wbDoc "RLV_IRR_Status" "RLV!`$E`$29"

# 3. Lists sheet: U9 & AA6
$listsDoc = Load-XmlFromZip $srcZip $sheetPath["Lists"]
Set-CellText $listsDoc 9 "U" "Custom category mix"
Set-CellText $listsDoc 6 "AA" "Split"
Sort-WorksheetChildren $listsDoc

# 4. Funding sheet: Unlevered Project IRR, NPV, BCR, Breakeven, Gearing in G4:H9
$fundDoc = Load-XmlFromZip $srcZip $sheetPath["Funding"]
Set-CellText    $fundDoc 4 "G" "Project IRR (p.a. nominal, unlevered)" $sFundLbl
Set-CellFormula $fundDoc 4 "H" 'IFERROR(12*IRR(K45:IP45,0.01),IFERROR(12*IRR(K45:IP45,-0.02),"n/a"))' $sFundPct
Set-CellText    $fundDoc 5 "G" "Project NPV (unlevered)" $sFundLbl
Set-CellFormula $fundDoc 5 "H" 'IF(SUM(K39:IP39)=0,0,IFERROR(NPV(In_DiscRate/12,K45:IP45),0))' $sFundCurr
Set-CellText    $fundDoc 6 "G" "Benefit-Cost Ratio (BCR)" $sFundLbl
Set-CellFormula $fundDoc 6 "H" 'IF(E17=0,0,E11/E17)' $sFundBcr
Set-CellText    $fundDoc 7 "G" "Cashflow breakeven month" $sFundLbl
Set-CellFormula $fundDoc 7 "H" 'IF(OR(E18<=0,I46>=0),0,MIN(In_Horizon,IFERROR(LOOKUP(2,1/(K46:IP46<0),K30:IP30)+1,0)))' $sFundInt
Set-CellText    $fundDoc 8 "G" "Peak gearing (peak debt / total cost)" $sFundLbl
Set-CellFormula $fundDoc 8 "H" 'IF(E17=0,0,E22/E17)' $sFundPct1
Set-CellText    $fundDoc 9 "G" "Equity to debt ratio (peak)" $sFundLbl
Set-CellFormula $fundDoc 9 "H" 'IF(E22=0,0,E23/E22)' $sFundPct1
Sort-WorksheetChildren $fundDoc

# 5. Setup sheet: Section 6 in B45:D52
$setupDoc = Load-XmlFromZip $srcZip $sheetPath["Setup"]
Set-CellText $setupDoc 45 "B" "6. RETURN TARGETS & DEAL METADATA" "405"
[void](Ensure-Cell $setupDoc 45 "C" "406")
[void](Ensure-Cell $setupDoc 45 "D" "407")
Ensure-Merge $setupDoc "B45:D45"
$setupRows = @(
  @{ r=46; lbl="Discount rate for Project NPV (% p.a.)"; val="0.2"; type="num"; st=$sSetupPct },
  @{ r=47; lbl="Target IRR for RLV (% p.a. nominal)";    val="0.2"; type="num"; st=$sSetupPct },
  @{ r=48; lbl="RLV IRR basis (Project / Equity)";        val="Project IRR"; type="txt"; st=$sUnlocked },
  @{ r=49; lbl="Project number / code";                   val=""; type="txt"; st=$sUnlocked },
  @{ r=50; lbl="Prepared for";                            val=""; type="txt"; st=$sUnlocked },
  @{ r=51; lbl="Developer";                               val=""; type="txt"; st=$sUnlocked },
  @{ r=52; lbl="Land owner";                              val=""; type="txt"; st=$sUnlocked }
)
foreach ($sr in $setupRows) {
  [void](Ensure-Row $setupDoc $sr.r "18.5")
  Set-CellText $setupDoc $sr.r "B" $sr.lbl "408"
  if ($sr.type -eq "num") {
    Set-CellNum $setupDoc $sr.r "C" $sr.val $sr.st
  } elseif ($sr.val -ne "") {
    Set-CellText $setupDoc $sr.r "C" $sr.val $sr.st
  } else {
    $cc = Ensure-Cell $setupDoc $sr.r "C" $sr.st
    while ($cc.HasChildNodes) { [void]$cc.RemoveChild($cc.FirstChild) }
    $cc.RemoveAttribute("t")
  }
  [void](Ensure-Cell $setupDoc $sr.r "D" "409")
  Ensure-Merge $setupDoc ("C" + $sr.r + ":D" + $sr.r)
}
# Add list DataValidation on Setup!C48
$setNsm = New-Object System.Xml.XmlNamespaceManager($setupDoc.NameTable)
$setNsm.AddNamespace("m", $NS_M)
$dvs = $setupDoc.SelectSingleNode("//m:dataValidations", $setNsm)
if ($null -eq $dvs) {
  $dvs = $setupDoc.CreateElement("dataValidations", $NS_M)
  [void]$setupDoc.DocumentElement.AppendChild($dvs)
}
$exDv = $dvs.SelectSingleNode("m:dataValidation[@sqref='C48']", $setNsm)
if ($null -eq $exDv) {
  $dv = $setupDoc.CreateElement("dataValidation", $NS_M)
  $dv.SetAttribute("type", "list")
  $dv.SetAttribute("allowBlank", "0")
  $dv.SetAttribute("showErrorMessage", "1")
  $dv.SetAttribute("sqref", "C48")
  $f1 = $setupDoc.CreateElement("formula1", $NS_M)
  $f1.InnerText = '"Project IRR,Equity IRR"'
  [void]$dv.AppendChild($f1)
  [void]$dvs.AppendChild($dv)
  $dvs.SetAttribute("count", [string]$dvs.SelectNodes("m:dataValidation", $setNsm).Count)
}
Sort-WorksheetChildren $setupDoc

# 6. RLV sheet: Rows 24..34 for Target-IRR RLV
$rlvDoc = Load-XmlFromZip $srcZip $sheetPath["RLV"]
Set-CellText $rlvDoc 24 "B" "RESIDUAL LAND VALUE (TARGET IRR)" $sRlvHdr
Set-CellText $rlvDoc 25 "B" "Target IRR"
Set-CellFormula $rlvDoc 25 "E" "In_TargetIRR" $sRlvPct
Set-CellText $rlvDoc 26 "B" "IRR basis"
Set-CellFormula $rlvDoc 26 "E" "In_RLVIRRBasis" $sRlvTxt
Set-CellText $rlvDoc 27 "B" "IRR achieved at RLV"
Set-CellNum $rlvDoc 27 "E" "0" $sRlvPct
Set-CellText $rlvDoc 28 "B" "RESIDUAL LAND VALUE (land price exc GST at target IRR)"
Set-CellNum $rlvDoc 28 "E" "0" $sRlvCurr
Set-CellText $rlvDoc 29 "B" "Status (Target IRR)"
Set-CellFormula $rlvDoc 29 "E" 'IF(N(E30)=0,"Not solved - click Solve RLV (IRR)",IF(OR(ABS(Funding!E9-E32)>1,ABS(Funding!E14-E33)>1,ABS(In_TargetIRR-E34)>0.000001),"Out of date - inputs changed since "&TEXT(E30,"dd-mmm-yy hh:mm")&". Re-solve.",E31))' $sRlvTxt
Set-CellText $rlvDoc 30 "B" "Last solved (IRR)"
Set-CellNum $rlvDoc 30 "E" "0" $sRlvDt
Set-CellText $rlvDoc 31 "B" "Result of last solve (IRR)"
Set-CellText $rlvDoc 31 "E" "" $sRlvTxt
Set-CellText $rlvDoc 32 "B" "Gross revenue at last IRR solve"
Set-CellNum $rlvDoc 32 "E" "0" $sRlvCurr
Set-CellText $rlvDoc 33 "B" "Dev costs at last IRR solve"
Set-CellNum $rlvDoc 33 "E" "0" $sRlvCurr
Set-CellText $rlvDoc 34 "B" "Target IRR at last solve"
Set-CellNum $rlvDoc 34 "E" "0" $sRlvPct
Sort-WorksheetChildren $rlvDoc

# 7. Summary sheet: metadata formulas + Institutional Return Metrics R56..R62 + Footnotes R64..R66
$sumDoc = Load-XmlFromZip $srcZip $sheetPath["Summary"]
# Ensure $sumNsm exists before Summary edits
$sumNsm = New-Object System.Xml.XmlNamespaceManager($sumDoc.NameTable)
$sumNsm.AddNamespace("m", $NS_M)
Set-CellFormula $sumDoc 6 "K" '"Prepared by: "&In_Prep&IF(In_PrepFor="","","   |   For: "&In_PrepFor)'
Set-CellFormula $sumDoc 7 "D" 'IF(AND(In_ProjNo="",In_Ref="",In_Loc=""),"",IF(In_ProjNo="","",In_ProjNo&"   |   ")&IF(In_Ref="",In_Loc,IF(In_Loc="",In_Ref,In_Ref&"   |   "&In_Loc)))'
Set-CellFormula $sumDoc 8 "D" 'TRIM(In_Opt&IF(AND(In_Opt<>"",In_Developer<>""),"   |   ","")&IF(In_Developer="","","Dev: "&In_Developer)&IF(AND(OR(In_Opt<>"",In_Developer<>""),In_LandOwner<>""),"   |   ","")&IF(In_LandOwner="","","Owner: "&In_LandOwner))'

[void](Ensure-Row $sumDoc 56 "21")
Set-CellText $sumDoc 56 "C" "Institutional Return Metrics & Valuation" "686"
foreach ($col in @("D","E","F","G","H","K")) { [void](Ensure-Cell $sumDoc 56 $col "687") }
Set-CellText $sumDoc 56 "I" "Per Lot" "688"
Set-CellText $sumDoc 56 "J" "Per Ha Site Area" "688"

$instRows = @(
  @{ r=57; n="5";  lbl="Residual Land Value (Target IRR)";
     note='="Target "&TEXT(In_TargetIRR,"0.0%")&" ("&In_RLVIRRBasis&IF(N(RLV_IRR_Value)>0,", ach. "&TEXT(RLV_IRR_Ach,"0.0%"),"")&")"&IF(ISNUMBER(SEARCH("Out of date",RLV_IRR_Status))," - out of date","")';
     val='IF(ISNUMBER(SEARCH("not achievable",RLV_IRR_Status)),"Not achievable",IF(N(RLV_IRR_Value)=0,"Not solved",RLV_IRR_Value))';
     st=$sSumCurr; perLot=$true },
  @{ r=58; n="6";  lbl="Project IRR (Unlevered)";
     note="Per annum, nominal (project cash flows before finance)";
     val="RES_ProjIRR"; st=$sSumPct2; perLot=$false },
  @{ r=59; n="7";  lbl="Project NPV (Unlevered)";
     note='="Discounted monthly at "&TEXT(In_DiscRate,"0.0%")&" p.a. nominal"';
     val="RES_NPV"; st=$sSumCurr; perLot=$true },
  @{ r=60; n="8";  lbl="Benefit-Cost Ratio (BCR)";
     note="Total revenue / total costs (incl. selling & finance)";
     val="RES_BCR"; st=$sSumBcr; perLot=$false },
  @{ r=61; n="9";  lbl="Cashflow Breakeven Date";
     note="First month cumulative cash flow stays positive";
     val='IF(RES_BreakevenM<=0,"N.A.",TEXT(EDATE(In_Start,RES_BreakevenM-1),"mmm-yy")&" (M"&RES_BreakevenM&")")';
     st=$sSumTxt; perLot=$false },
  @{ r=62; n="10"; lbl="Peak Gearing (Debt / Cost)";
     note="Simultaneous peak debt / total project costs";
     val="RES_Gearing"; st=$sSumPct1; perLot=$false }
)
foreach ($ir in $instRows) {
  [void](Ensure-Row $sumDoc $ir.r "18")
  Set-CellNum $sumDoc $ir.r "C" $ir.n "27"
  Set-CellText $sumDoc $ir.r "D" $ir.lbl $sSumLbl
  if ($ir.note.StartsWith("=")) {
    Set-CellFormula $sumDoc $ir.r "E" $ir.note.Substring(1) $sSumNote
  } else {
    Set-CellText $sumDoc $ir.r "E" $ir.note $sSumNote
  }
  foreach ($col in @("F","G","K")) { [void](Ensure-Cell $sumDoc $ir.r $col $sSumWhite) }
  Set-CellFormula $sumDoc $ir.r "H" $ir.val $ir.st
  if ($ir.perLot) {
    Set-CellFormula $sumDoc $ir.r "I" ("IF(ISNUMBER(H" + $ir.r + "),IF(Rev_TotLots=0,0,H" + $ir.r + "/Rev_TotLots),"""")") $sSumCurrM
    Set-CellFormula $sumDoc $ir.r "J" ("IF(ISNUMBER(H" + $ir.r + "),IF(In_Site=0,0,H" + $ir.r + "/In_Site),"""")") $sSumCurrM
  } else {
    [void](Ensure-Cell $sumDoc $ir.r "I" $sSumWhite)
    [void](Ensure-Cell $sumDoc $ir.r "J" $sSumWhite)
  }
}

# Clear old Footnotes at R72..R77 (covered by shifted chart) and write unified Footnotes 1..7 at R82..R88
for ($fr = 72; $fr -le 77; $fr++) {
  $oldC = $sumDoc.SelectSingleNode("//m:sheetData/m:row[@r='$fr']/m:c[@r='C$fr']", $sumNsm)
  if ($null -ne $oldC) { while ($oldC.HasChildNodes) { [void]$oldC.RemoveChild($oldC.FirstChild) }; $oldC.RemoveAttribute("t") }
}
$fnLines = @(
  "Footnotes:",
  "1. Net Development Profit: total revenue (after GST) less total costs including selling costs, interest and finance fees.",
  "2. Development Margin: profit divided by total costs including selling costs (Estate Master convention).",
  "3. Residual Land Value (Margin / IRR): maximum land purchase price (exc GST) achieving target margin or target IRR (Project/Equity) with duty, GST and finance recalculated.",
  "4. Equity IRR: nominal annual rate (monthly IRR x 12) of monthly equity injections and distributions after debt drawdowns, interest and repayments.",
  "5. Project IRR & NPV: unlevered pre-finance nominal returns (monthly rests) before debt drawdowns, interest and fees.",
  "6. Benefit-Cost Ratio (BCR): total revenue after GST divided by total project costs (incl. selling and finance).  7. Revenue is inc GST; costs normalised to exc GST via per-category basis & GST Y/N flag."
)
for ($fi = 0; $fi -lt $fnLines.Count; $fi++) {
  $fr = 82 + $fi
  [void](Ensure-Row $sumDoc $fr "12.5")
  Set-CellText $sumDoc $fr "C" $fnLines[$fi] $sFootnote
}

# Shift Summary funding chart anchor down by +9 rows (from=55..70 -> 63..78 = Excel rows 64..79)
$drawDoc = Load-XmlFromZip $srcZip "xl/drawings/drawing1.xml"
$drNsm = New-Object System.Xml.XmlNamespaceManager($drawDoc.NameTable)
$drNsm.AddNamespace("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")
foreach ($anc in $drawDoc.SelectNodes("//xdr:twoCellAnchor", $drNsm)) {
  $frNode = $anc.SelectSingleNode("xdr:from/xdr:row", $drNsm)
  $toNode = $anc.SelectSingleNode("xdr:to/xdr:row", $drNsm)
  if ($null -ne $frNode -and [int]$frNode.InnerText -eq 55) {
    $frNode.InnerText = "63"
    $toNode.InnerText = "78"
  }
}

# Ensure 1-page A4 print fit on Summary
$sp = $sumDoc.SelectSingleNode("//m:sheetPr", $sumNsm)
if ($null -ne $sp) {
  $psp = $sp.SelectSingleNode("m:pageSetUpPr", $sumNsm)
  if ($null -eq $psp) { $psp = $sumDoc.CreateElement("pageSetUpPr", $NS_M); [void]$sp.AppendChild($psp) }
  $psp.SetAttribute("fitToPage", "1")
}
$ps = $sumDoc.SelectSingleNode("//m:pageSetup", $sumNsm)
if ($null -ne $ps) {
  $ps.SetAttribute("fitToWidth", "1")
  $ps.SetAttribute("fitToHeight", "1")
}
Sort-WorksheetChildren $sumDoc

# 8. Costs sheet: Contingency custom mix + Civil Cont. + Prof % of Civil/% of GRV + Pre-sale Comm Split + v43 tag
$costsDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
# Contingency custom category flags (AA251..AE251) & civil contingency rate (AF251)
Set-CellText $costsDoc 251 "AA" "Y"
Set-CellText $costsDoc 251 "AB" "Y"
Set-CellText $costsDoc 251 "AC" "Y"
Set-CellText $costsDoc 251 "AD" "N"
Set-CellText $costsDoc 251 "AE" "N"
Set-CellNum  $costsDoc 251 "AF" "0"
# Live hint in H251
Set-CellFormula $costsDoc 251 "H" 'IF(In_ContMeth=6,"Mix: "&IF(Cont_Inc_Prof="Y","Prof ","")&IF(Cont_Inc_Civ="Y","Civil ","")&IF(Cont_Inc_Stat="Y","Stat ","")&IF(Cont_Inc_Mkt="Y","Mkt ","")&IF(Cont_Inc_Hold="Y","Hold",""),"")&IF(N(Cont_CivRate)>0,"  + "&TEXT(Cont_CivRate,"0.0%")&" Civil Cont.","")' $sContHint

# Pre-sale commission split defaults (AA1180..AA1181)
Set-CellNum $costsDoc 1180 "AA" "0.5"
Set-CellNum $costsDoc 1181 "AA" "0.5"

# Split E260:E559 into its own DataValidation with % of Civil & % of GRV
$cNsm = New-Object System.Xml.XmlNamespaceManager($costsDoc.NameTable)
$cNsm.AddNamespace("m", $NS_M)
$cDvs = $costsDoc.SelectSingleNode("//m:dataValidations", $cNsm)
foreach ($dv in @($cDvs.SelectNodes("m:dataValidation", $cNsm))) {
  $sq = $dv.GetAttribute("sqref")
  if ($sq -match '\bE260:E559\b') {
    $newSq = ($sq -replace '\s*\bE260:E559\b\s*', ' ').Trim() -replace '\s{2,}', ' '
    $dv.SetAttribute("sqref", $newSq)
  }
}
$dvProf = $costsDoc.CreateElement("dataValidation", $NS_M)
$dvProf.SetAttribute("type", "list")
$dvProf.SetAttribute("allowBlank", "1")
$dvProf.SetAttribute("showErrorMessage", "1")
$dvProf.SetAttribute("sqref", "E260:E559")
$pf1 = $costsDoc.CreateElement("formula1", $NS_M)
$pf1.InnerText = '"Fixed,Per Lot,% of Civil,% of GRV"'
[void]$dvProf.AppendChild($pf1)
[void]$cDvs.AppendChild($dvProf)
$cDvs.SetAttribute("count", [string]$cDvs.SelectNodes("m:dataValidation", $cNsm).Count)

# Replace Costs!H260:H559 with explicit per-row formulas supporting % of Civil and % of GRV
for ($r = 260; $r -le 559; $r++) {
  $fTxt = 'IF(T' + $r + '<0,0,IF(E' + $r + '="% of Civil",IF(T' + $r + '>0,SUMIF($T$567:$T$866,T' + $r + ',$H$567:$H$866),SUM($H$567:$H$866))*IF(F' + $r + '="",N(G' + $r + '),N(F' + $r + ')),IF(E' + $r + '="% of GRV",IF(T' + $r + '>0,N(INDEX(Revenue!$J$7:$J$56,T' + $r + ')),N(Revenue!$J$57)+N(Revenue!$J$112))*IF(F' + $r + '="",N(G' + $r + '),N(F' + $r + ')),IF(E' + $r + '="Per Lot",IF(T' + $r + '>0,N(INDEX(Rev_StgLots,T' + $r + ')),N(Rev_TotLots)),IF(F' + $r + '="",1,N(F' + $r + ')))*N(G' + $r + ')/IF(AND(In_GSTBasis_PROF="Inc GST",OR(M' + $r + '=TRUE,M' + $r + '="Y")),1+In_GSTRate,1))))'
  Set-CellFormula $costsDoc $r "H" $fTxt
}

# Bump Costs!V1 -> v43
Set-CellText $costsDoc 1 "V" "v43"
Sort-WorksheetChildren $costsDoc

# 9. Calc sheet: Contingency mix/civil cont. (G1095/J1095) + Pre-sale commission split (E114/E115, K114:IP115)
$calcDoc = Load-XmlFromZip $srcZip $sheetPath["Calc"]
Set-CellFormula $calcDoc 1095 "G" 'IF(In_ContMeth=5,0,IF(In_ContMeth=6,(IF(Cont_Inc_Prof="Y",I1162,0)+IF(Cont_Inc_Civ="Y",I1163,0)+IF(Cont_Inc_Stat="Y",I1165,0)+IF(Cont_Inc_Mkt="Y",I1166,0)+IF(Cont_Inc_Hold="Y",I1167,0)),IF(OR(In_ContMeth=3,In_ContMeth=4),I1163-IF(AND(In_ContMeth=4,Calc_Live),F1163,0),I1162+I1163+I1165+I1166+I1167-IF(AND(In_ContMeth=2,Calc_Live),F1162+F1163+F1165+F1166+F1167,0))))'
Set-CellFormula $calcDoc 1095 "J" 'IF(In_ContMeth=5,0,In_ContRate*G1095)+N(Cont_CivRate)*I1163'
Set-CellFormula $calcDoc 114 "E" 'IF(In_ResiCommAt="Pre-sale",0,IF(In_ResiCommAt="Split",1-MAX(0,MIN(1,N(In_ResiCommPrePct))),1))'
Set-CellFormula $calcDoc 115 "E" 'IF(In_SuperCommAt="Pre-sale",0,IF(In_SuperCommAt="Split",1-MAX(0,MIN(1,N(In_SuperCommPrePct))),1))'
for ($ci = 11; $ci -le 250; $ci++) {
  $col = Idx-ToCol $ci
  Set-CellFormula $calcDoc 114 $col ("(" + $col + "111*`$E`$114+SUM(" + $col + "1641:" + $col + "1690)*(1-`$E`$114))*In_ResiComm")
  Set-CellFormula $calcDoc 115 $col ("(" + $col + "112*`$E`$115+SUM(" + $col + "1692:" + $col + "1741)*(1-`$E`$115))*In_SuperComm")
}
Sort-WorksheetChildren $calcDoc

# 10. User Guide H2 -> v43  |  xFEASO
$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
Set-CellText $ugDoc 2 "H" "v43  |  xFEASO"
Sort-WorksheetChildren $ugDoc

# Write output ZIP copying all untouched parts byte-for-byte
$overrides = @{}
$overrides["xl/workbook.xml"]        = Get-XmlBytes $wbDoc
$overrides["xl/styles.xml"]          = Get-XmlBytes $stDoc
$overrides[$sheetPath["Lists"]]      = Get-XmlBytes $listsDoc
$overrides[$sheetPath["Funding"]]    = Get-XmlBytes $fundDoc
$overrides[$sheetPath["Setup"]]      = Get-XmlBytes $setupDoc
$overrides[$sheetPath["RLV"]]        = Get-XmlBytes $rlvDoc
$overrides[$sheetPath["Summary"]]    = Get-XmlBytes $sumDoc
$overrides[$sheetPath["Costs"]]      = Get-XmlBytes $costsDoc
$overrides[$sheetPath["Calc"]]       = Get-XmlBytes $calcDoc
$overrides["xl/drawings/drawing1.xml"] = Get-XmlBytes $drawDoc
$overrides[$sheetPath["User Guide"]] = Get-XmlBytes $ugDoc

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
