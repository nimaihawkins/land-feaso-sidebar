param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v36.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v37.xlsx"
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

function Get-Row([xml]$doc, [int]$rn) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  return $doc.SelectSingleNode("//m:sheetData/m:row[@r='$rn']", $nsm)
}

function Get-Cell([xml]$doc, [string]$addr) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  return $doc.SelectSingleNode("//m:sheetData/m:row/m:c[@r='$addr']", $nsm)
}

function Set-InlineStr([xml]$doc, [string]$addr, [string]$text) {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { Write-Warning "Missing cell $addr"; return }
  $c.RemoveAll() | Out-Null
  $sAttr = ""
  # Caller can re-apply style if needed via Set-InlineStrKeepStyle
}

function Add-MergeCell([xml]$doc, [string]$ref) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $mcs = $doc.SelectSingleNode("//m:worksheet/m:mergeCells", $nsm)
  if ($null -eq $mcs) {
    $mcs = $doc.CreateElement("mergeCells", $NS_M)
    [void]$doc.DocumentElement.AppendChild($mcs)
  }
  foreach ($ex in $mcs.SelectNodes("m:mergeCell", $nsm)) {
    if ($ex.GetAttribute("ref") -eq $ref) { return }
  }
  $mc = $doc.CreateElement("mergeCell", $NS_M)
  $mc.SetAttribute("ref", $ref)
  [void]$mcs.AppendChild($mc)
  $mcs.SetAttribute("count", [string]($mcs.SelectNodes("m:mergeCell", $nsm).Count))
}

function Set-CellInlineKeepStyle([xml]$doc, [string]$addr, [string]$text) {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { return $false }
  $sAttr = $c.GetAttribute("s")
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.SetAttribute("r", $addr)
  if ($sAttr) { $c.SetAttribute("s", $sAttr) }
  $c.SetAttribute("t", "inlineStr")
  $isEl = $doc.CreateElement("is", $NS_M)
  $tEl = $doc.CreateElement("t", $NS_M)
  if ($text.StartsWith(" ") -or $text.EndsWith(" ")) {
    $sp = $doc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace")
    $sp.Value = "preserve"
    [void]$tEl.Attributes.Append($sp)
  }
  $tEl.InnerText = $text
  [void]$isEl.AppendChild($tEl)
  [void]$c.AppendChild($isEl)
  return $true
}

function Set-CellFormulaKeepStyle([xml]$doc, [string]$addr, [string]$formula, [string]$cacheVal = "", [string]$tAttr = "") {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { return $false }
  $sAttr = $c.GetAttribute("s")
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $c.SetAttribute("r", $addr)
  if ($sAttr) { $c.SetAttribute("s", $sAttr) }
  if ($tAttr) { $c.SetAttribute("t", $tAttr) }
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
  if ($cacheVal -ne "") {
    $vEl = $doc.CreateElement("v", $NS_M)
    $vEl.InnerText = $cacheVal
    [void]$c.AppendChild($vEl)
  }
  return $true
}

function Set-SharedString([xml]$ssDoc, [int]$idx, [string]$text) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($ssDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $sis = $ssDoc.SelectNodes("//m:sst/m:si", $nsm)
  if ($idx -lt 0 -or $idx -ge $sis.Count) { return }
  $si = $sis[$idx]
  while ($si.HasChildNodes) { [void]$si.RemoveChild($si.FirstChild) }
  $tEl = $ssDoc.CreateElement("t", $NS_M)
  if ($text.StartsWith(" ") -or $text.EndsWith(" ")) {
    $sp = $ssDoc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace")
    $sp.Value = "preserve"
    [void]$tEl.Attributes.Append($sp)
  }
  $tEl.InnerText = $text
  [void]$si.AppendChild($tEl)
}

function Get-SharedStringIdx([xml]$doc, [string]$addr) {
  $c = Get-Cell $doc $addr
  if ($null -eq $c) { return -1 }
  if ($c.GetAttribute("t") -ne "s") { return -1 }
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $v = $c.SelectSingleNode("m:v", $nsm)
  if ($null -eq $v) { return -1 }
  return [int]$v.InnerText
}

function Set-ColWidth([xml]$doc, [int]$colIdx, [double]$newWidth, [int]$hidden = -1) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $colsEl = $doc.SelectSingleNode("//m:worksheet/m:cols", $nsm)
  if ($null -eq $colsEl) { return }
  $allCols = @($colsEl.SelectNodes("m:col", $nsm))
  foreach ($col in $allCols) {
    $mn = [int]$col.GetAttribute("min")
    $mx = [int]$col.GetAttribute("max")
    if ($colIdx -ge $mn -and $colIdx -le $mx) {
      $styleAttr = $col.GetAttribute("style")
      $origW = $col.GetAttribute("width")
      $origCw = $col.GetAttribute("customWidth")
      $origHid = $col.GetAttribute("hidden")
      $parent = $col.ParentNode

      if ($mn -lt $colIdx) {
        $left = $col.CloneNode($true)
        $left.SetAttribute("min", [string]$mn)
        $left.SetAttribute("max", [string]($colIdx - 1))
        [void]$parent.InsertBefore($left, $col)
      }

      $mid = $col.CloneNode($true)
      $mid.SetAttribute("min", [string]$colIdx)
      $mid.SetAttribute("max", [string]$colIdx)
      if ($newWidth -gt 0) {
        $mid.SetAttribute("width", [string]$newWidth)
        $mid.SetAttribute("customWidth", "1")
      }
      if ($hidden -eq 1) { $mid.SetAttribute("hidden", "1") }
      elseif ($hidden -eq 0) { $mid.RemoveAttribute("hidden") }
      [void]$parent.InsertBefore($mid, $col)

      if ($mx -gt $colIdx) {
        $right = $col.CloneNode($true)
        $right.SetAttribute("min", [string]($colIdx + 1))
        $right.SetAttribute("max", [string]$mx)
        [void]$parent.InsertBefore($right, $col)
      }

      [void]$parent.RemoveChild($col)
      return
    }
  }
  # Not covered by existing <col>: append new <col>
  $nc = $doc.CreateElement("col", $NS_M)
  $nc.SetAttribute("min", [string]$colIdx)
  $nc.SetAttribute("max", [string]$colIdx)
  if ($newWidth -gt 0) {
    $nc.SetAttribute("width", [string]$newWidth)
    $nc.SetAttribute("customWidth", "1")
  }
  if ($hidden -eq 1) { $nc.SetAttribute("hidden", "1") }
  [void]$colsEl.AppendChild($nc)
}

function Clone-StyleWithWrap([xml]$stDoc, [int]$baseStyleIdx) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $xfs = $xfsEl.SelectNodes("m:xf", $nsm)
  $clone = $xfs[$baseStyleIdx].CloneNode($true)
  $clone.SetAttribute("applyAlignment", "1")
  $al = $clone.SelectSingleNode("m:alignment", $nsm)
  if ($null -eq $al) {
    $al = $stDoc.CreateElement("alignment", $NS_M)
    [void]$clone.AppendChild($al)
  }
  $al.SetAttribute("wrapText", "1")
  [void]$xfsEl.AppendChild($clone)
  $newIdx = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($newIdx + 1))
  return $newIdx
}

function Clone-StyleWithNumFmt([xml]$stDoc, [int]$baseStyleIdx, [string]$fmtCode) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $nfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:numFmts", $nsm)
  $maxId = 180
  if ($null -eq $nfsEl) {
    $nfsEl = $stDoc.CreateElement("numFmts", $NS_M)
    [void]$stDoc.DocumentElement.InsertBefore($nfsEl, $stDoc.DocumentElement.FirstChild)
  }
  $nfId = -1
  foreach ($nf in $nfsEl.SelectNodes("m:numFmt", $nsm)) {
    $id = [int]$nf.GetAttribute("numFmtId")
    if ($id -gt $maxId) { $maxId = $id }
    if ($nf.GetAttribute("formatCode") -eq $fmtCode) { $nfId = $id }
  }
  if ($nfId -lt 0) {
    $nfId = $maxId + 1
    $nnf = $stDoc.CreateElement("numFmt", $NS_M)
    $nnf.SetAttribute("numFmtId", [string]$nfId)
    $nnf.SetAttribute("formatCode", $fmtCode)
    [void]$nfsEl.AppendChild($nnf)
    $nfsEl.SetAttribute("count", [string]($nfsEl.SelectNodes("m:numFmt", $nsm).Count))
  }
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $xfs = $xfsEl.SelectNodes("m:xf", $nsm)
  $clone = $xfs[$baseStyleIdx].CloneNode($true)
  $clone.SetAttribute("numFmtId", [string]$nfId)
  $clone.SetAttribute("applyNumberFormat", "1")
  [void]$xfsEl.AppendChild($clone)
  $newIdx = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($newIdx + 1))
  return $newIdx
}

function Clone-StyleStripRightMedium([xml]$stDoc, [int]$baseStyleIdx) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $bordersEl = $stDoc.SelectSingleNode("//m:styleSheet/m:borders", $nsm)
  $xfs = $xfsEl.SelectNodes("m:xf", $nsm)
  $xf = $xfs[$baseStyleIdx]
  $bId = [int]($(if ($xf.GetAttribute("borderId")) { $xf.GetAttribute("borderId") } else { "0" }))
  $borders = $bordersEl.SelectNodes("m:border", $nsm)
  $bClone = $borders[$bId].CloneNode($true)
  $rEl = $bClone.SelectSingleNode("m:right", $nsm)
  if ($null -ne $rEl -and $rEl.GetAttribute("style") -eq "medium") {
    $rEl.RemoveAttribute("style")
    while ($rEl.HasChildNodes) { [void]$rEl.RemoveChild($rEl.FirstChild) }
  }
  [void]$bordersEl.AppendChild($bClone)
  $newBId = $bordersEl.SelectNodes("m:border", $nsm).Count - 1
  $bordersEl.SetAttribute("count", [string]($newBId + 1))

  $clone = $xf.CloneNode($true)
  $clone.SetAttribute("borderId", [string]$newBId)
  $clone.SetAttribute("applyBorder", "1")
  [void]$xfsEl.AppendChild($clone)
  $newIdx = $xfsEl.SelectNodes("m:xf", $nsm).Count - 1
  $xfsEl.SetAttribute("count", [string]($newIdx + 1))
  return $newIdx
}

function Add-WhiteZeroDxf([xml]$stDoc) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $dxfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:dxfs", $nsm)
  if ($null -eq $dxfsEl) { return -1 }
  $dxf = $stDoc.CreateElement("dxf", $NS_M)
  $font = $stDoc.CreateElement("font", $NS_M)
  $col = $stDoc.CreateElement("color", $NS_M)
  $col.SetAttribute("rgb", "FF999999")
  [void]$font.AppendChild($col)
  [void]$dxf.AppendChild($font)
  $fill = $stDoc.CreateElement("fill", $NS_M)
  $pf = $stDoc.CreateElement("patternFill", $NS_M)
  $pf.SetAttribute("patternType", "solid")
  $bg = $stDoc.CreateElement("bgColor", $NS_M)
  $bg.SetAttribute("rgb", "FFFFFFFF")
  [void]$pf.AppendChild($bg)
  [void]$fill.AppendChild($pf)
  [void]$dxf.AppendChild($fill)
  [void]$dxfsEl.AppendChild($dxf)
  $cnt = $dxfsEl.SelectNodes("m:dxf", $nsm).Count
  $dxfsEl.SetAttribute("count", [string]$cnt)
  return ($cnt - 1)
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

# Track style caches so we don't bloat styles.xml
$wrapCache = @{}
function Get-WrapStyle([int]$si) {
  if (-not $wrapCache.ContainsKey($si)) { $wrapCache[$si] = Clone-StyleWithWrap $stDoc $si }
  return $wrapCache[$si]
}
$stripRMedCache = @{}
function Get-StripRMedStyle([int]$si) {
  if (-not $stripRMedCache.ContainsKey($si)) { $stripRMedCache[$si] = Clone-StyleStripRightMedium $stDoc $si }
  return $stripRMedCache[$si]
}

# 1. SETUP
$d = Load-XmlFromZip $srcZip $sheetPath["Setup"]
[void](Set-CellInlineKeepStyle $d "B1" "xFEASO - PROJECT SETUP")
[void](Set-CellInlineKeepStyle $d "H2" "Horizon, Stages & Escalation toggled in xFEASO sidebar.")
$f15 = Get-Cell $d "F15"
if ($null -ne $f15) {
  $curS = [int]$f15.GetAttribute("s")
  $f15.SetAttribute("s", [string](Get-WrapStyle $curS))
}
$r15 = Get-Row $d 15
if ($null -ne $r15) { $r15.SetAttribute("ht", "27"); $r15.SetAttribute("customHeight", "1") }
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Setup"]] = Get-XmlBytes $d
Write-Output "Patched Setup"

# 2. SUMMARY
$d = Load-XmlFromZip $srcZip $sheetPath["Summary"]
[void](Set-CellFormulaKeepStyle $d "D6" 'IF(In_Name="","",In_Name)' "" "str")
[void](Set-CellFormulaKeepStyle $d "D7" 'IF(AND(In_Ref="",In_Loc=""),"",IF(In_Ref="",In_Loc,IF(In_Loc="",In_Ref,In_Ref&"   |   "&In_Loc)))' "" "str")
[void](Set-CellFormulaKeepStyle $d "D8" 'IF(In_Opt="","",In_Opt)' "" "str")
[void](Set-CellFormulaKeepStyle $d "E43" '"Target "&TEXT(In_Target,"0.0%")&" (achieved "&TEXT(RLV_Margin,"0.00%")&")"&IF(ISNUMBER(SEARCH("Out of date",RLV_Status))," - out of date","")' "" "str")
[void](Set-CellInlineKeepStyle $d "C77" "5. Revenue is entered inclusive of GST; costs can be entered Ex or Inc GST per category (normalised via per-line GST Y/N). GST on costs assumed reclaimed in the month incurred.")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Summary"]] = Get-XmlBytes $d
Write-Output "Patched Summary"

# 3. CHART sheet + all chart XML axis numFmts
$d = Load-XmlFromZip $srcZip $sheetPath["Chart"]
[void](Set-CellFormulaKeepStyle $d "B7" 'IF(Funding!E23=0,"-","Cash invested: $"&TEXT(Funding!E23/1000000,"#,##0.0")&"M  |  Equity IRR: "&IF(ISNUMBER(Funding!E21),TEXT(Funding!E21,"0.0%"),"n/a"))' "" "str")
[void](Set-CellFormulaKeepStyle $d "I7" 'IF(Funding!E22=0,"-","Peak Debt: $"&TEXT(Funding!E22/1000000,"#,##0.0")&"M  |  Interest & Fees: $"&TEXT((Funding!E15+Funding!E16)/1000000,"#,##0.0")&"M")' "" "str")
[void](Set-CellFormulaKeepStyle $d "P7" 'IF(Cashflow!I147=0,"-","Gearing saves $"&TEXT((-Cashflow!I147-Funding!E23)/1000000,"#,##0.0")&"M ("&TEXT(IFERROR((-Cashflow!I147-Funding!E23)/Cashflow!I147,0),"0.0%")&")")' "" "str")
[void](Set-CellFormulaKeepStyle $d "W7" 'IF(Summary!H41=0,"-","Dev Margin: "&IF(ISNUMBER(Funding!E19),TEXT(Funding!E19,"0.0%"),"n/a")&"  |  $"&TEXT(IFERROR(Funding!E18/Rev_TotLots,0),"#,##0")&"/lot")' "" "str")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Chart"]] = Get-XmlBytes $d

foreach ($entry in $srcZip.Entries) {
  if ($entry.FullName -match '^xl/charts/chart\d+\.xml$') {
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $ctxt = $sr.ReadToEnd(); $sr.Close()
    $ctxt = $ctxt.Replace('formatCode="&quot;$&quot;#,##0&quot;M&quot;"', 'formatCode="&quot;$&quot;#,##0.0&quot;M&quot;"')
    $ctxt = $ctxt.Replace('formatCode="&quot;$&quot;#,##0&quot;M&quot;;\(&quot;$&quot;#,##0&quot;M&quot;\);&quot;0&quot;"', 'formatCode="&quot;$&quot;#,##0.0&quot;M&quot;;\(&quot;$&quot;#,##0.0&quot;M&quot;\);&quot;$0.0M&quot;"')
    $ctxt = $ctxt.Replace('formatCode="&quot;$&quot;#,##0,,&quot;M&quot;"', 'formatCode="&quot;$&quot;#,##0.0,,&quot;M&quot;"')
    $patchedParts[$entry.FullName] = [System.Text.Encoding]::UTF8.GetBytes($ctxt)
  }
}
Write-Output "Patched Chart + chart*.xml axes"

# 4. LOANS
$d = Load-XmlFromZip $srcZip $sheetPath["Loans"]
[void](Set-CellInlineKeepStyle $d "B2" "One row per facility. Cream/blue = manual input; mint/green = linked; white/grey = calculated or inactive. Switch Rate Basis to Floating to tie any loan to the Row 9 monthly Cash Rate curve.")
Set-ColWidth $d 8 21.5
Set-ColWidth $d 10 19.5
$r38 = Get-Cell $d "R38"
if ($null -ne $r38) {
  $r38.SetAttribute("s", [string](Get-WrapStyle ([int]$r38.GetAttribute("s"))))
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Loans"]] = Get-XmlBytes $d
Write-Output "Patched Loans"

# 5. COSTS (version stamp V1='v37' + clean Contingency helper text)
$d = Load-XmlFromZip $srcZip $sheetPath["Costs"]
[void](Set-CellInlineKeepStyle $d "V1" "v37")
[void](Set-CellInlineKeepStyle $d "D251" "One line, no GL code (no invoices are coded to contingency - when used, allocate to the relevant cost lines). Auto-calculated on Row 253 from method & rate above, or type a fixed $ override in G254 below.")
[void](Set-CellInlineKeepStyle $d "G251" "Auto-calculated on Row 253 from method & rate, or type a fixed $ override in G254 below.")
$g251 = Get-Cell $d "G251"
if ($null -ne $g251) { $g251.SetAttribute("s", [string](Get-WrapStyle ([int]$g251.GetAttribute("s")))) }
$r251 = Get-Row $d 251
if ($null -ne $r251) { $r251.SetAttribute("ht", "28"); $r251.SetAttribute("customHeight", "1") }
$d251 = Get-Cell $d "D251"
if ($null -ne $d251) { $d251.SetAttribute("s", [string](Get-WrapStyle ([int]$d251.GetAttribute("s")))) }
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Costs"]] = Get-XmlBytes $d
Write-Output "Patched Costs"

# 6. REVENUE
$d = Load-XmlFromZip $srcZip $sheetPath["Revenue"]
$nsm = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
$nsm.AddNamespace("m", $NS_M)
foreach ($dv in $d.SelectNodes("//m:dataValidations/m:dataValidation", $nsm)) {
  if ($dv.GetAttribute("sqref") -eq "F60") {
    $dv.SetAttribute("error", "Enter a whole number from 0 to 50")
  }
}
[void](Set-CellInlineKeepStyle $d "B115" "Use the xFEASO sidebar to add, remove, or reorder stages and superlots.")
for ($rn = 7; $rn -le 56; $rn++) {
  $cv = Get-Cell $d "V$rn"
  if ($null -ne $cv -and $cv.GetAttribute("t") -eq "s") {
    $si = Get-SharedStringIdx $d "V$rn"
    if ($si -ge 0) {
      [void](Set-CellInlineKeepStyle $d "V$rn" "Derived from sales rate (Critical Path)")
    }
  }
}
# Reset active cell selection to B1 so Stage 9 dropdown arrow is not stuck open
$sel = $d.SelectSingleNode("//m:sheetViews/m:sheetView/m:selection", $nsm)
if ($null -ne $sel) {
  $sel.SetAttribute("activeCell", "B1")
  $sel.SetAttribute("sqref", "B1")
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Revenue"]] = Get-XmlBytes $d
Write-Output "Patched Revenue"

# 7. CASHFLOW (hide col A so 'Show' never leaks 'ow', hide H5=-99 sentinel via ;;;, widen D/E, extend R1 banner, wrap R2)
$d = Load-XmlFromZip $srcZip $sheetPath["Cashflow"]
Set-ColWidth $d 1 2 1
Set-ColWidth $d 2 2 0
Set-ColWidth $d 4 6.5
Set-ColWidth $d 5 10.5
$hiddenNumFmtStyle = Clone-StyleWithNumFmt $stDoc ([int](Get-Cell $d "H5").GetAttribute("s")) ";;;"
(Get-Cell $d "H5").SetAttribute("s", [string]$hiddenNumFmtStyle)
# Extend R1 dark charcoal fill across M1:T1 (matching C1:L1 style 32)
$r1 = Get-Row $d 1
if ($null -ne $r1) {
  $nsmCF = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
  $nsmCF.AddNamespace("m", $NS_M)
  foreach ($colL in @("M","N","O","P","Q","R","S","T")) {
    $ex = $r1.SelectSingleNode("m:c[@r='${colL}1']", $nsmCF)
    if ($null -eq $ex) {
      $nc = $d.CreateElement("c", $NS_M)
      $nc.SetAttribute("r", "${colL}1")
      $nc.SetAttribute("s", "32")
      [void]$r1.AppendChild($nc)
    } else {
      $ex.SetAttribute("s", "32")
    }
  }
}
$r2 = Get-Row $d 2
if ($null -ne $r2) { $r2.SetAttribute("ht", "26"); $r2.SetAttribute("customHeight", "1") }
$cfB2 = Get-Cell $d "B2"
if ($null -ne $cfB2) { $cfB2.SetAttribute("s", [string](Get-WrapStyle ([int]$cfB2.GetAttribute("s")))) }
Add-MergeCell $d "B2:T2"
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Cashflow"]] = Get-XmlBytes $d
Write-Output "Patched Cashflow"

# 8. STAGE SUMMARY
$d = Load-XmlFromZip $srcZip $sheetPath["Stage Summary"]
Set-ColWidth $d 3 34
[void](Set-CellInlineKeepStyle $d "B26" "Note: Stage Dev Costs include direct stage costs, tagged global works, and stage contingency as allocated on Loans!G96:G119. Superlot revenue and global unallocated costs reconcile net development profit back to Summary!H41.")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Stage Summary"]] = Get-XmlBytes $d
Write-Output "Patched Stage Summary"

# 9. GL CODES
$d = Load-XmlFromZip $srcZip $sheetPath["GL Codes"]
Set-ColWidth $d 3 46
Set-ColWidth $d 5 48
[void](Set-CellInlineKeepStyle $d "C23" "Medium Density")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["GL Codes"]] = Get-XmlBytes $d
Write-Output "Patched GL Codes"

# 10. ACTUALS & COST REPORT
$d = Load-XmlFromZip $srcZip $sheetPath["Actuals"]
[void](Set-CellInlineKeepStyle $d "B2" "Paste transactions from row 8 (columns C-J). Costs exc GST. Revenue / settlements as the gross sale price inc GST (same basis as the feasibility).")
[void](Set-CellInlineKeepStyle $d "B3" "GL code: pick from the list or paste the 5-digit code (e.g. 50008). Stage is optional - pick Global or Stage n; blank = reported in 'All stages'.")
Set-ColWidth $d 4 21
Set-ColWidth $d 9 17
Set-ColWidth $d 10 17
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Actuals"]] = Get-XmlBytes $d

$d = Load-XmlFromZip $srcZip $sheetPath["Cost Report"]
$nsmCR = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
$nsmCR.AddNamespace("m", $NS_M)
foreach ($dv in $d.SelectNodes("//m:dataValidations/m:dataValidation", $nsmCR)) {
  if ($dv.GetAttribute("sqref") -eq "D5") {
    $dv.SetAttribute("error", "Actuals are only used in Live mode (xFEASO sidebar Project Mode) - enter a month 1-240")
    $f1 = $dv.SelectSingleNode("m:formula1", $nsmCR)
    if ($null -ne $f1) { $f1.InnerText = 'AND(In_Mode="Live",D5>=1,D5<=240,INT(D5)=D5)' }
  }
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Cost Report"]] = Get-XmlBytes $d
Write-Output "Patched Actuals & Cost Report"

# 11. CRITICAL PATH (shorten B10, strip right:medium on merge starts S5:S16)
$d = Load-XmlFromZip $srcZip $sheetPath["Critical Path"]
[void](Set-CellInlineKeepStyle $d "B9" "DA / Planning Permit timeframe (months)")
[void](Set-CellInlineKeepStyle $d "B10" "Civil completion to settlements (months)")
for ($rn = 5; $rn -le 16; $rn++) {
  $cs = Get-Cell $d "S$rn"
  if ($null -ne $cs) {
    $curS = [int]$cs.GetAttribute("s")
    $cs.SetAttribute("s", [string](Get-StripRMedStyle $curS))
  }
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Critical Path"]] = Get-XmlBytes $d
Write-Output "Patched Critical Path"

# 12. GANTT (wrap B2, fix orphan '| 10 stages' in B3)
$d = Load-XmlFromZip $srcZip $sheetPath["Gantt"]
$r2 = Get-Row $d 2
if ($null -ne $r2) { $r2.SetAttribute("ht", "26"); $r2.SetAttribute("customHeight", "1") }
$gB2 = Get-Cell $d "B2"
if ($null -ne $gB2) { $gB2.SetAttribute("s", [string](Get-WrapStyle ([int]$gB2.GetAttribute("s")))) }
Add-MergeCell $d "B2:Z2"
[void](Set-CellFormulaKeepStyle $d "B3" 'IF(TRIM(In_Name&"")="","",In_Name&"  |  ")&In_NStages&" stages"&IF(Rev_SuperLots>0," + "&Rev_SuperLots&" superlots","")' "" "str")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Gantt"]] = Get-XmlBytes $d
Write-Output "Patched Gantt"

# 13. SENSITIVITY (zero-macro wording + neutral white CF when blank)
$d = Load-XmlFromZip $srcZip $sheetPath["Sensitivity"]
[void](Set-CellInlineKeepStyle $d "B3" "Instant formula-driven stress testing around the live Base Case. Edit cream/blue % levers in Section 1 to model Downside / Upside scenarios; matrices update dynamically.")
$whiteDxfId = Add-WhiteZeroDxf $stDoc
if ($whiteDxfId -ge 0) {
  $nsmSn = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
  $nsmSn.AddNamespace("m", $NS_M)
  foreach ($cf in $d.SelectNodes("//m:conditionalFormatting", $nsmSn)) {
    $sq = $cf.GetAttribute("sqref")
    if ($sq -eq "D20:J25" -or $sq -eq "E14:G14") {
      # Shift existing priorities +1 and insert blank-guard at priority 1
      foreach ($r in $cf.SelectNodes("m:cfRule", $nsmSn)) {
        $p = [int]$r.GetAttribute("priority")
        $r.SetAttribute("priority", [string]($p + 1))
      }
      $guard = $d.CreateElement("cfRule", $NS_M)
      $guard.SetAttribute("type", "expression")
      $guard.SetAttribute("dxfId", [string]$whiteDxfId)
      $guard.SetAttribute("priority", "1")
      $guard.SetAttribute("stopIfTrue", "1")
      $fEl = $d.CreateElement("formula", $NS_M)
      $fEl.InnerText = "Summary!`$H`$24=0"
      [void]$guard.AppendChild($fEl)
      [void]$cf.InsertBefore($guard, $cf.FirstChild)
    }
  }
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Sensitivity"]] = Get-XmlBytes $d
Write-Output "Patched Sensitivity"

# 14. USER GUIDE (update v12 -> v37, remove VBA/macro instructions, update colour legend)
$d = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
[void](Set-CellInlineKeepStyle $d "H2" "v37  |  xFEASO")
[void](Set-CellInlineKeepStyle $d "E7" "Enter project metadata, Start Date, Gross Site Area, NDA, State (auto-loads Transfer Duty, Land Tax & default Council Rate), GST Treatment, Escalation, and Stage count/names. Use the xFEASO sidebar to add, remove, or reorder stages cleanly.")
[void](Set-CellInlineKeepStyle $d "E9" "Enter land purchase tranches and duty overrides, then use the xFEASO sidebar (Settings > Templates & Links) to push benchmark professional, civil, statutory, marketing, and holding costs from Standard Fees into Costs.")
[void](Set-CellInlineKeepStyle $d "E10" "Enter stage lot counts, average prices (inc GST), and settlement spans on Revenue - or build lot-by-lot pricing on the Lots tab and toggle Tie Revenue to Lot Table in the xFEASO sidebar.")
[void](Set-CellInlineKeepStyle $d "E12" "Click Solve RLV in the xFEASO sidebar after final edits. Review Summary (single A4 Portrait IC sheet), Stage Summary, Sensitivity, Chart, Cashflow, and Gantt. Confirm Model Health shows 10/10 OK.")
[void](Set-CellInlineKeepStyle $d "E13" "Once acquired, switch Project Mode in the xFEASO sidebar from FEASIBILITY to LIVE. Paste accounting GL transactions into Actuals (columns C-J), lock Original Budget on Cost Report, and track monthly variances.")
[void](Set-CellInlineKeepStyle $d "B17" "Mint / Forest Green")
[void](Set-CellInlineKeepStyle $d "G25" "Configure project; manage stages, Horizon & RLV via xFEASO sidebar.")
[void](Set-CellInlineKeepStyle $d "D29" "Company-wide benchmark cost templates (per lot, % of civil, fixed) linked into Costs via xFEASO sidebar.")
[void](Set-CellInlineKeepStyle $d "G36" "Switch Project Mode to LIVE in sidebar; lock Original Budget.")
[void](Set-CellInlineKeepStyle $d "G37" "Do not edit manually; managed by transparent formulas (100% macro-free).")
[void](Set-CellInlineKeepStyle $d "C42" "Revenue inputs are INCLUSIVE of GST. Each Costs category can be entered Ex or Inc GST (toggled in the xFEASO sidebar) and normalised via per-line GST (Y/N). GST treatment is controlled on Setup.")
[void](Set-CellInlineKeepStyle $d "C43" "Solved iteratively via the xFEASO sidebar Solve RLV button (JS Secant solver) through the full duty, GST, and debt waterfall. Re-run whenever key assumptions change (Summary flags stale RLV).")
[void](Set-CellInlineKeepStyle $d "C44" "100% macro-free (.xlsx) - safe for banks, valuers, and JV partners. Keep Model Horizon at 10 years (120m) unless your project cashflows extend longer (up to 20 years / 240m).")
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["User Guide"]] = Get-XmlBytes $d
Write-Output "Patched User Guide"

# 15. LISTS (reset stale Kagaru Prev_StgNames AH4:AH53 to clean Stage 1..50 defaults)
$d = Load-XmlFromZip $srcZip $sheetPath["Lists"]
for ($i = 1; $i -le 50; $i++) {
  $rn = 3 + $i
  [void](Set-CellInlineKeepStyle $d "AH$rn" "Stage $i")
}
Sort-WorksheetChildren $d
$patchedParts[$sheetPath["Lists"]] = Get-XmlBytes $d
Write-Output "Patched Lists"

# Save patched styles.xml
$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc

# Write output ZIP copying all untouched entries byte-for-byte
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
