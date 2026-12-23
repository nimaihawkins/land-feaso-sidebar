param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v39.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v40.xlsx"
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
  "legacyDrawing","legacyDrawingHF","picture","oleObjects","controls",
  "webPublishItems","tableParts","extLst"
)
$ORDER_INDEX = @{}
for ($i = 0; $i -lt $CT_WORKSHEET_ORDER.Count; $i++) { $ORDER_INDEX[$CT_WORKSHEET_ORDER[$i]] = $i }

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

function Sort-SheetRows([xml]$doc) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $sd = $doc.SelectSingleNode("//m:sheetData", $nsm)
  if ($null -eq $sd) { return }
  $rows = @($sd.SelectNodes("m:row", $nsm))
  $sorted = $rows | Sort-Object { [int]$_.GetAttribute("r") }
  foreach ($r in $sorted) { [void]$sd.AppendChild($r) }
}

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

function Clone-Xf([xml]$stDoc, [int]$baseIdx, [int]$nfId = -1, [string]$hAlign = "", [int]$locked = -1) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $clone = $xfsEl.SelectNodes("m:xf", $nsm)[$baseIdx].CloneNode($true)
  if ($nfId -ge 0) { $clone.SetAttribute("numFmtId", [string]$nfId); $clone.SetAttribute("applyNumberFormat", "1") }
  if ($hAlign -ne "") {
    $clone.SetAttribute("applyAlignment", "1")
    $al = $clone.SelectSingleNode("m:alignment", $nsm)
    if ($null -eq $al) {
      $al = $stDoc.CreateElement("alignment", $NS_M)
      $existingPr = $clone.SelectSingleNode("m:protection", $nsm)
      $existingExt = $clone.SelectSingleNode("m:extLst", $nsm)
      if ($null -ne $existingPr) { [void]$clone.InsertBefore($al, $existingPr) }
      elseif ($null -ne $existingExt) { [void]$clone.InsertBefore($al, $existingExt) }
      else { [void]$clone.AppendChild($al) }
    }
    $al.SetAttribute("horizontal", $hAlign)
    $al.SetAttribute("vertical", "center")
  }
  if ($locked -ge 0) {
    $clone.SetAttribute("applyProtection", "1")
    $pr = $clone.SelectSingleNode("m:protection", $nsm)
    if ($null -eq $pr) {
      $pr = $stDoc.CreateElement("protection", $NS_M)
      $existingExt2 = $clone.SelectSingleNode("m:extLst", $nsm)
      if ($null -ne $existingExt2) { [void]$clone.InsertBefore($pr, $existingExt2) }
      else { [void]$clone.AppendChild($pr) }
    }
    $pr.SetAttribute("locked", [string]$locked)
  }
  [void]$xfsEl.AppendChild($clone)
  $idx = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($idx + 1))
  return $idx
}

Write-Output "Reading $InPath (FileShare.ReadWrite)..."
$inFs = New-Object System.IO.FileStream($InPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$srcZip = New-Object System.IO.Compression.ZipArchive($inFs, [System.IO.Compression.ZipArchiveMode]::Read)

$wbDoc = Load-XmlFromZip $srcZip "xl/workbook.xml"
$relsDoc = Load-XmlFromZip $srcZip "xl/_rels/workbook.xml.rels"
$stDoc = Load-XmlFromZip $srcZip "xl/styles.xml"
$ssDoc = Load-XmlFromZip $srcZip "xl/sharedStrings.xml"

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
# PART 1: ADD 'Rolling Precinct' DXF & INPUT STYLE IN xl/styles.xml
# ==============================================================================
$stNsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
$stNsm.AddNamespace("m", $NS_M)
$dxfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:dxfs", $stNsm)
$dxf = $stDoc.CreateElement("dxf", $NS_M)
# Strict CT_Dxf child order: <font> BEFORE <fill>
$dFont = $stDoc.CreateElement("font", $NS_M)
[void]$dFont.AppendChild($stDoc.CreateElement("b", $NS_M))
$dColor = $stDoc.CreateElement("color", $NS_M)
$dColor.SetAttribute("rgb", "FF6B21A8")
[void]$dFont.AppendChild($dColor)
[void]$dxf.AppendChild($dFont)
$dFill = $stDoc.CreateElement("fill", $NS_M)
$dPF = $stDoc.CreateElement("patternFill", $NS_M)
$dPF.SetAttribute("patternType", "solid")
$dBg = $stDoc.CreateElement("bgColor", $NS_M)
$dBg.SetAttribute("rgb", "FFF3E8FF")
[void]$dPF.AppendChild($dBg)
[void]$dFill.AppendChild($dPF)
[void]$dxf.AppendChild($dFill)
[void]$dxfsEl.AppendChild($dxf)
$dxfPrecinctId = $dxfsEl.SelectNodes("m:dxf", $stNsm).Count - 1
$dxfsEl.SetAttribute("count", [string]($dxfPrecinctId + 1))

# Clone cream unlocked cell style from CP!G17 (style 512 or check F35=41) -> centered text, numFmtId=0, locked=0
$sStgType = [string](Clone-Xf $stDoc 41 0 "center" 0)
$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc
Write-Output "Added Precinct DXF id=$dxfPrecinctId and cellXf=$sStgType in styles.xml"

# ==============================================================================
# PART 2: UPDATE CRITICAL PATH (sheet8.xml) WITH ROW 36 STAGE TYPE & FORMULAS
# ==============================================================================
$cpDoc = Load-XmlFromZip $srcZip $sheetPath["Critical Path"]
$cpNsm = New-Object System.Xml.XmlNamespaceManager($cpDoc.NameTable)
$cpNsm.AddNamespace("m", $NS_M)

$row36 = $cpDoc.SelectSingleNode("//m:sheetData/m:row[@r='36']", $cpNsm)
if ($null -eq $row36) {
  $sd = $cpDoc.SelectSingleNode("//m:sheetData", $cpNsm)
  $row36 = $cpDoc.CreateElement("row", $NS_M)
  $row36.SetAttribute("r", "36")
  [void]$sd.AppendChild($row36)
}
$row36.SetAttribute("ht", "16")
$row36.SetAttribute("customHeight", "1")

# Copy B35..E35 styles onto B36..E36
Set-CellText $cpDoc 36 "B" "Stage Type (Single | Precinct)" "497"
foreach ($cl in @("C","D","E")) { [void](Ensure-Cell $cpDoc 36 $cl "10") }

# Populate F36:BC36 with "Single"
for ($s = 1; $s -le 50; $s++) {
  $col = Idx-ToCol (5 + $s)
  Set-CellText $cpDoc 36 $col "Single" $sStgType
}

# Add mergeCell B36:E36
$mcs = $cpDoc.SelectSingleNode("//m:mergeCells", $cpNsm)
$mc = $cpDoc.CreateElement("mergeCell", $NS_M)
$mc.SetAttribute("ref", "B36:E36")
[void]$mcs.AppendChild($mc)
$mcs.SetAttribute("count", [string]($mcs.SelectNodes("m:mergeCell", $cpNsm).Count))

# Add list dataValidation for F36:BC36
$dvs = $cpDoc.SelectSingleNode("//m:dataValidations", $cpNsm)
$dv = $cpDoc.CreateElement("dataValidation", $NS_M)
$dv.SetAttribute("type", "list")
$dv.SetAttribute("allowBlank", "0")
$dv.SetAttribute("showErrorMessage", "1")
$dv.SetAttribute("sqref", "F36:BC36")
$f1 = $cpDoc.CreateElement("formula1", $NS_M)
$f1.InnerText = '"Single,Precinct"'
[void]$dv.AppendChild($f1)
[void]$dvs.AppendChild($dv)
$dvs.SetAttribute("count", [string]($dvs.SelectNodes("m:dataValidation", $cpNsm).Count))

# Label N104 = EstFinalSettle and patch per-stage formulas for s=1..50
Set-CellText $cpDoc 104 "N" "EstFinalSettle"
for ($s = 1; $s -le 50; $s++) {
  $r = 39 + $s
  $h = 104 + $s
  $c = Idx-ToCol (5 + $s)

  $fO = 'IF($D' + $r + '<>"Y","",IF(AND(Prog_Mode="Detailed",' + $c + '$36="Precinct"),MAX(MAX(1,N(' + $c + '$31)),IF(D' + $h + '>0,ROUNDUP(N(E' + $r + ')/D' + $h + ',0),1)),MAX(1,IF(Prog_Mode="Detailed",N(' + $c + '$31),Prog_CT))))'
  $fM = 'IF($D' + $r + '<>"Y","",IF(AND(Prog_Mode="Detailed",' + $c + '$36="Precinct"),K' + $r + '+MAX(1,N(' + $c + '$31))-1+N(' + $c + '$32),L' + $r + '+IF(Prog_Mode="Detailed",N(' + $c + '$32),Prog_CS)))'
  $fT = 'IF($D' + $r + '<>"Y","",MIN(1,MAX(0,(IF(AND(Prog_Mode="Detailed",' + $c + '$36="Precinct"),MAX(1,N(' + $c + '$31)),O' + $r + ')+IF(Prog_Mode="Detailed",N(' + $c + '$32),Prog_CS))/MAX(1,M' + $r + '-F' + $r + '+1))))'
  $fU = 'IF($D' + $r + '<>"Y","",IF(1+IF(Prog_Mode="Detailed",N(' + $c + '$29),Prog_DA)+IF(Prog_Mode="Detailed",N(' + $c + '$30),Prog_Buf)>G' + $r + '-H' + $r + ',"DA-Gated",IF(AND(Prog_Mode="Detailed",' + $c + '$36="Precinct"),"Rolling Precinct",IF((O' + $r + '+IF(Prog_Mode="Detailed",N(' + $c + '$32),Prog_CS))>IF(D' + $h + '>0,ROUNDUP(N(E' + $r + ')/D' + $h + ',0),999),"Construction-Led",IF(AND(Prog_QPSLink="Y",K' + $h + '>0),"QPS-Gated","Sales-Led")))))'
  $fN = 'IF($D' + $r + '<>"Y",0,IF(AND(Prog_Mode="Detailed",' + $c + '$36="Precinct"),M' + $r + '+O' + $r + '-1,M' + $r + '))'

  Set-CellFormula $cpDoc $r "O" $fO
  Set-CellFormula $cpDoc $r "M" $fM
  Set-CellFormula $cpDoc $r "T" $fT
  Set-CellFormula $cpDoc $r "U" $fU
  Set-CellFormula $cpDoc $h "N" $fN
}

# Update G18 (Last stage settles in month) & S9 (Stage Drivers)
Set-CellFormula $cpDoc 18 "G" 'IF(COUNT(M40:M89)=0,"",MAX(N105:N154))'
Set-CellFormula $cpDoc 9 "S" '="S:"&COUNTIF(U40:U89,"Sales-Led")&"  Q:"&COUNTIF(U40:U89,"QPS-Gated")&"  C:"&COUNTIF(U40:U89,"Construction-Led")&"  D:"&COUNTIF(U40:U89,"DA-Gated")&IF(COUNTIF(U40:U89,"Rolling Precinct")>0,"  P:"&COUNTIF(U40:U89,"Rolling Precinct"),"")'.TrimStart('=')

# Add soft-purple conditional formatting for "Rolling Precinct" on U40:U89 and S8:U8
$maxPri = 1
foreach ($cr in $cpDoc.SelectNodes("//m:conditionalFormatting/m:cfRule", $cpNsm)) {
  $p = [int]$cr.GetAttribute("priority")
  if ($p -gt $maxPri) { $maxPri = $p }
}
foreach ($cfSpec in @(
  @("U40:U89", 'U40="Rolling Precinct"'),
  @("S8:U8",   '$S$8="Rolling Precinct"')
)) {
  $maxPri++
  $cf = $cpDoc.CreateElement("conditionalFormatting", $NS_M)
  $cf.SetAttribute("sqref", $cfSpec[0])
  $cr = $cpDoc.CreateElement("cfRule", $NS_M)
  $cr.SetAttribute("type", "expression")
  $cr.SetAttribute("dxfId", [string]$dxfPrecinctId)
  $cr.SetAttribute("priority", [string]$maxPri)
  $fm = $cpDoc.CreateElement("formula", $NS_M)
  $fm.InnerText = $cfSpec[1]
  [void]$cr.AppendChild($fm)
  [void]$cf.AppendChild($cr)
  [void]$cpDoc.DocumentElement.AppendChild($cf)
}

Sort-SheetRows $cpDoc
Sort-WorksheetChildren $cpDoc
$patchedParts[$sheetPath["Critical Path"]] = Get-XmlBytes $cpDoc
Write-Output "Patched Critical Path with Rolling Precinct row 36 & formulas"

# Add Prog_StgType definedName in workbook.xml
$dnsEl = $wbDoc.SelectSingleNode("//m:definedNames", $wbNsm)
$existingDn = $dnsEl.SelectSingleNode("m:definedName[@name='Prog_StgType']", $wbNsm)
if ($null -eq $existingDn) {
  $dn = $wbDoc.CreateElement("definedName", $NS_M)
  $dn.SetAttribute("name", "Prog_StgType")
  $dn.InnerText = "'Critical Path'!`$F`$36:`$BC`$36"
  [void]$dnsEl.AppendChild($dn)
}
$patchedParts["xl/workbook.xml"] = Get-XmlBytes $wbDoc

# ==============================================================================
# PART 3: VERSION BUMPS (Costs!V1, User Guide!H2, JV Footer, 1,500 -> 5,000 lots)
# ==============================================================================
$coDoc = Load-XmlFromZip $srcZip $sheetPath["Costs"]
Set-CellText $coDoc 1 "V" "v40"
Sort-WorksheetChildren $coDoc
$patchedParts[$sheetPath["Costs"]] = Get-XmlBytes $coDoc

$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
Set-CellText $ugDoc 2 "H" "v40  |  xFEASO"
Sort-WorksheetChildren $ugDoc
$patchedParts[$sheetPath["User Guide"]] = Get-XmlBytes $ugDoc

$jvDoc = Load-XmlFromZip $srcZip $sheetPath["JV Waterfall"]
$jvNsm = New-Object System.Xml.XmlNamespaceManager($jvDoc.NameTable)
$jvNsm.AddNamespace("m", $NS_M)
$of = $jvDoc.SelectSingleNode("//m:headerFooter/m:oddFooter", $jvNsm)
if ($null -ne $of) { $of.InnerText = "&L&8xFEASO v40  |  &F&R&8Page &P of &N" }
Sort-WorksheetChildren $jvDoc
$patchedParts[$sheetPath["JV Waterfall"]] = Get-XmlBytes $jvDoc

# Update legacy "up to 1,500 lots" -> "up to 5,000 lots" in sharedStrings.xml
$ssTxt = (New-Object System.IO.StreamReader($srcZip.GetEntry("xl/sharedStrings.xml").Open(), [System.Text.Encoding]::UTF8)).ReadToEnd()
if ($ssTxt.Contains("1,500 lots")) {
  $ssTxt = $ssTxt.Replace("1,500 lots", "5,000 lots")
  $patchedParts["xl/sharedStrings.xml"] = [System.Text.Encoding]::UTF8.GetBytes($ssTxt)
  Write-Output "Updated '1,500 lots' -> '5,000 lots' in sharedStrings.xml"
}

# Write output ZIP
if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
$outFs = New-Object System.IO.FileStream($OutPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$dstZip = New-Object System.IO.Compression.ZipArchive($outFs, [System.IO.Compression.ZipArchiveMode]::Create)
foreach ($entry in $srcZip.Entries) {
  if ($entry.FullName -eq "xl/calcChain.xml") { continue }
  $ne = $dstZip.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
  $ds = $ne.Open()
  if ($patchedParts.ContainsKey($entry.FullName)) {
    $b = $patchedParts[$entry.FullName]
    $ds.Write($b, 0, $b.Length)
  } else {
    $ss = $entry.Open()
    $ss.CopyTo($ds)
    $ss.Close()
  }
  $ds.Close()
}
$dstZip.Dispose(); $outFs.Close()
$srcZip.Dispose(); $inFs.Close()
Write-Output "SUCCESS: Wrote $OutPath"
