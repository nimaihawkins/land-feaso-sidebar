param(
  [string]$InPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v38.xlsx",
  [string]$OutPath = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v39.xlsx"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Pure PowerShell 5.1 regex helpers (zero csc.exe dependency, runs inside sandbox!)
$script:COL_CACHE = @{}
function Col-ToIdx([string]$col) {
  $u = $col.ToUpperInvariant()
  if ($script:COL_CACHE.ContainsKey($u)) { return $script:COL_CACHE[$u] }
  $n = 0
  foreach ($ch in $u.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
  $script:COL_CACHE[$u] = $n
  return $n
}

$script:IDX_CACHE = @{}
function Idx-ToCol([int]$idx) {
  if ($script:IDX_CACHE.ContainsKey($idx)) { return $script:IDX_CACHE[$idx] }
  $s = ""; $n = $idx
  while ($n -gt 0) {
    $rem = [int](($n - 1) % 26)
    $s = [char]([int](65 + $rem)) + $s
    $n = [int][math]::Floor(($n - 1) / 26)
  }
  $script:IDX_CACHE[$idx] = $s
  return $s
}

function Shift-CellRef([string]$refToken, [int]$minColIdx) {
  if ($refToken -match '^(\$?)([A-Z]{1,3})(\$?\d+)$') {
    $ci = Col-ToIdx $Matches[2]
    if ($ci -ge $minColIdx) { return $Matches[1] + (Idx-ToCol ($ci + 1)) + $Matches[3] }
  }
  return $refToken
}

function Shift-Sqref([string]$sqref, [int]$minColIdx) {
  return [regex]::Replace($sqref, '\b(\$?[A-Z]{1,3}\$?\d+)\b', { param($m) Shift-CellRef $m.Groups[1].Value $minColIdx })
}

$script:RxRevOnly = New-Object System.Text.RegularExpressions.Regex('Revenue!(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?', [System.Text.RegularExpressions.RegexOptions]::Compiled)
$script:RxExtOrCell = New-Object System.Text.RegularExpressions.Regex('"(?:""|[^"])*"|((?:''[^'']+''|[A-Za-z0-9_]+)!)(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?|(?<![A-Za-z0-9_!])(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![A-Za-z0-9_(])', [System.Text.RegularExpressions.RegexOptions]::Compiled)

function Shift-ExtRev([string]$text, [int]$minColIdx) {
  if ([string]::IsNullOrEmpty($text) -or $text.IndexOf("Revenue!") -lt 0) { return $text }
  return $script:RxRevOnly.Replace($text, {
    param($m)
    $a = Shift-CellRef $m.Groups[1].Value $minColIdx
    if ($m.Groups[2].Success -and $m.Groups[2].Value -ne "") {
      return "Revenue!${a}:" + (Shift-CellRef $m.Groups[2].Value $minColIdx)
    }
    return "Revenue!$a"
  })
}

function Shift-RevInt([string]$formula, [int]$minColIdx) {
  if ([string]::IsNullOrEmpty($formula)) { return $formula }
  return $script:RxExtOrCell.Replace($formula, {
    param($m)
    if ($m.Groups[1].Success) {
      if ($m.Groups[1].Value -ieq "Revenue!") {
        $a = Shift-CellRef $m.Groups[2].Value $minColIdx
        if ($m.Groups[3].Success -and $m.Groups[3].Value -ne "") {
          return $m.Groups[1].Value + $a + ":" + (Shift-CellRef $m.Groups[3].Value $minColIdx)
        }
        return $m.Groups[1].Value + $a
      }
      return $m.Value
    }
    if ($m.Groups[4].Success) {
      $a = Shift-CellRef $m.Groups[4].Value $minColIdx
      if ($m.Groups[5].Success -and $m.Groups[5].Value -ne "") {
        return $a + ":" + (Shift-CellRef $m.Groups[5].Value $minColIdx)
      }
      return $a
    }
    return $m.Value
  })
}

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

function Set-CellFormula([xml]$doc, [int]$rn, [string]$colL, [string]$formula, [string]$styleIdx = "", [string]$tAttr = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  if ($tAttr -ne "") { $c.SetAttribute("t", $tAttr) }
  $fEl = $doc.CreateElement("f", $NS_M)
  $fEl.InnerText = $formula
  [void]$c.AppendChild($fEl)
}

function Set-CellNum([xml]$doc, [int]$rn, [string]$colL, [string]$numStr, [string]$styleIdx = "") {
  $c = Ensure-Cell $doc $rn $colL $styleIdx
  while ($c.HasChildNodes) { [void]$c.RemoveChild($c.FirstChild) }
  $c.RemoveAttribute("t")
  $vEl = $doc.CreateElement("v", $NS_M)
  $vEl.InnerText = $numStr
  [void]$c.AppendChild($vEl)
}

function Add-NumFmt([xml]$stDoc, [string]$fmtCode) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $nfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:numFmts", $nsm)
  $maxId = 180
  foreach ($nf in $nfsEl.SelectNodes("m:numFmt", $nsm)) {
    $id = [int]$nf.GetAttribute("numFmtId")
    if ($id -gt $maxId) { $maxId = $id }
    if ($nf.GetAttribute("formatCode") -eq $fmtCode) { return $id }
  }
  $newId = $maxId + 1
  $nnf = $stDoc.CreateElement("numFmt", $NS_M)
  $nnf.SetAttribute("numFmtId", [string]$newId)
  $nnf.SetAttribute("formatCode", $fmtCode)
  [void]$nfsEl.AppendChild($nnf)
  $nfsEl.SetAttribute("count", [string]($nfsEl.SelectNodes("m:numFmt", $nsm).Count))
  return $newId
}

function Clone-Xf([xml]$stDoc, [int]$baseIdx, [int]$nfId = -1, [int]$fontId = -1, [int]$fillId = -1, [int]$borderId = -1, [string]$hAlign = "", [int]$wrap = -1, [int]$locked = -1) {
  $nsm = New-Object System.Xml.XmlNamespaceManager($stDoc.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  $xfsEl = $stDoc.SelectSingleNode("//m:styleSheet/m:cellXfs", $nsm)
  $clone = $xfsEl.SelectNodes("m:xf", $nsm)[$baseIdx].CloneNode($true)
  if ($nfId -ge 0) { $clone.SetAttribute("numFmtId", [string]$nfId); $clone.SetAttribute("applyNumberFormat", "1") }
  if ($fontId -ge 0) { $clone.SetAttribute("fontId", [string]$fontId); $clone.SetAttribute("applyFont", "1") }
  if ($fillId -ge 0) { $clone.SetAttribute("fillId", [string]$fillId); $clone.SetAttribute("applyFill", "1") }
  if ($borderId -ge 0) { $clone.SetAttribute("borderId", [string]$borderId); $clone.SetAttribute("applyBorder", "1") }
  if ($hAlign -ne "" -or $wrap -ge 0) {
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
    if ($hAlign -ne "") { $al.SetAttribute("horizontal", $hAlign) }
    if ($wrap -eq 1) { $al.SetAttribute("wrapText", "1") }
    elseif ($wrap -eq 0) { $al.RemoveAttribute("wrapText") }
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
$ctDoc = Load-XmlFromZip $srcZip "[Content_Types].xml"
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

# ==============================================================================
# PART 1: INSERT Revenue!H ("Rebates ($/lot)") & SHIFT H..Y -> I..Z
# ==============================================================================
Write-Output "Shifting Revenue!H..Y -> I..Z across Revenue sheet..."
$rvDoc = Load-XmlFromZip $srcZip $sheetPath["Revenue"]
$rvNsm = New-Object System.Xml.XmlNamespaceManager($rvDoc.NameTable)
$rvNsm.AddNamespace("m", $NS_M)

# 1a. Shift <cols> min/max >= 8 and insert new Col H (width 13.5)
$colsEl = $rvDoc.SelectSingleNode("//m:worksheet/m:cols", $rvNsm)
$origCols = @($colsEl.SelectNodes("m:col", $rvNsm))
foreach ($c in $origCols) {
  $mn = [int]$c.GetAttribute("min")
  $mx = [int]$c.GetAttribute("max")
  if ($mn -ge 8) {
    $c.SetAttribute("min", [string]($mn + 1))
    $c.SetAttribute("max", [string]($mx + 1))
  } elseif ($mx -ge 8) {
    $c.SetAttribute("max", "7")
    $rClone = $c.CloneNode($true)
    $rClone.SetAttribute("min", "9")
    $rClone.SetAttribute("max", [string]($mx + 1))
    [void]$colsEl.InsertAfter($rClone, $c)
  }
}
$newHCol = $rvDoc.CreateElement("col", $NS_M)
$newHCol.SetAttribute("min", "8")
$newHCol.SetAttribute("max", "8")
$newHCol.SetAttribute("width", "13.5")
$newHCol.SetAttribute("customWidth", "1")
$insRef = $colsEl.SelectNodes("m:col", $rvNsm) | Where-Object { [int]$_.GetAttribute("min") -ge 9 } | Select-Object -First 1
if ($null -ne $insRef) { [void]$colsEl.InsertBefore($newHCol, $insRef) } else { [void]$colsEl.AppendChild($newHCol) }

# 1b. Shift cells right-to-left inside each row + shift internal formulas
foreach ($row in $rvDoc.SelectNodes("//m:sheetData/m:row", $rvNsm)) {
  $cells = @($row.SelectNodes("m:c", $rvNsm))
  for ($i = $cells.Count - 1; $i -ge 0; $i--) {
    $cell = $cells[$i]
    $addr = $cell.GetAttribute("r")
    if ($addr -match '^([A-Z]+)(\d+)$') {
      $colL = $Matches[1]; $rn = $Matches[2]
      $cIdx = Col-ToIdx $colL
      $fEl = $cell.SelectSingleNode("m:f", $rvNsm)
      if ($null -ne $fEl) {
        if ($fEl.InnerText -ne "") {
          $fEl.InnerText = Shift-RevInt $fEl.InnerText 8
        }
        $refAttr = $fEl.GetAttribute("ref")
        if ($refAttr) {
          $fEl.SetAttribute("ref", (Shift-Sqref $refAttr 8))
        }
      }
      if ($cIdx -ge 8) {
        $cell.SetAttribute("r", (Idx-ToCol ($cIdx + 1)) + $rn)
      }
    }
  }
}

# 1c. Shift mergeCells, conditionalFormatting, dataValidations
foreach ($mc in $rvDoc.SelectNodes("//m:mergeCells/m:mergeCell", $rvNsm)) {
  $mc.SetAttribute("ref", (Shift-Sqref $mc.GetAttribute("ref") 8))
}
foreach ($cf in $rvDoc.SelectNodes("//m:conditionalFormatting", $rvNsm)) {
  $cf.SetAttribute("sqref", (Shift-Sqref $cf.GetAttribute("sqref") 8))
  foreach ($fEl in $cf.SelectNodes("m:cfRule/m:formula", $rvNsm)) {
    $fEl.InnerText = Shift-RevInt $fEl.InnerText 8
  }
}
foreach ($dv in $rvDoc.SelectNodes("//m:dataValidations/m:dataValidation", $rvNsm)) {
  $dv.SetAttribute("sqref", (Shift-Sqref $dv.GetAttribute("sqref") 8))
  foreach ($fn in @("formula1", "formula2")) {
    $fEl = $dv.SelectSingleNode("m:$fn", $rvNsm)
    if ($null -ne $fEl -and $fEl.InnerText -notmatch '^"') {
      $fEl.InnerText = Shift-RevInt $fEl.InnerText 8
    }
  }
}

# 1d. Populate new Col H (Rebates) and update I ($/m2) & J (Revenue) formulas
$g1 = $rvDoc.SelectSingleNode("//m:sheetData/m:row[@r='1']/m:c[@r='G1']", $rvNsm)
if ($null -ne $g1) { [void](Ensure-Cell $rvDoc 1 "H" $g1.GetAttribute("s")) }
Set-CellText $rvDoc 6 "H" "Rebates ($/lot)" "462"
Set-CellText $rvDoc 61 "H" "Rebates ($ ex GST)" "462"
for ($r = 7; $r -le 56; $r++) {
  [void](Ensure-Cell $rvDoc $r "H" "122")
  Set-CellFormula $rvDoc $r "I" ("IF(N(F$r)=0,0,MAX(0,N(G$r)-N(H$r))/F$r)") "116"
  Set-CellFormula $rvDoc $r "J" ("IF(D$r=""Y"",N(E$r)*MAX(0,N(G$r)-N(H$r)),0)") "116"
}
Set-CellFormula $rvDoc 57 "H" 'IF(E57=0,0,SUMPRODUCT(--(D7:D56="Y"),E7:E56,H7:H56)/E57)' "477"
Set-CellFormula $rvDoc 57 "I" 'IF(SUMPRODUCT(--($D$7:$D$56="Y"),$E$7:$E$56,$F$7:$F$56)=0,0,SUMPRODUCT(--($D$7:$D$56="Y"),$E$7:$E$56,MAX(0,$G$7:$G$56-$H$7:$H$56))/SUMPRODUCT(--($D$7:$D$56="Y"),$E$7:$E$56,$F$7:$F$56))' "477"
Set-CellFormula $rvDoc 57 "J" 'SUM(J7:J56)' "477"
# Use safe non-array formula for I57 (avoid CSE in legacy Excel)
Set-CellFormula $rvDoc 57 "I" 'IF(SUMPRODUCT(--($D$7:$D$56="Y"),$E$7:$E$56,$F$7:$F$56)=0,0,J57/SUMPRODUCT(--($D$7:$D$56="Y"),$E$7:$E$56,$F$7:$F$56))' "477"

for ($r = 62; $r -le 111; $r++) {
  [void](Ensure-Cell $rvDoc $r "H" "122")
  Set-CellFormula $rvDoc $r "I" ("IF(F$r=0,0,MAX(0,N(G$r)-N(H$r))/F$r)") "116"
  Set-CellFormula $rvDoc $r "J" ("IF(D$r=""Y"",MAX(0,N(G$r)-N(H$r))*(1+IF(In_GSTTreat=GST_NONE,0,In_GSTRate)),0)") "116"
}
Set-CellFormula $rvDoc 112 "H" 'SUMIF($D$62:$D$111,"Y",H62:H111)' "477"
Set-CellFormula $rvDoc 112 "J" 'SUM(J62:J111)' "477"

# Reset selection to B1
$sel = $rvDoc.SelectSingleNode("//m:sheetViews/m:sheetView/m:selection", $rvNsm)
if ($null -ne $sel) { $sel.SetAttribute("activeCell", "B1"); $sel.SetAttribute("sqref", "B1") }

# Update Revenue title note subtly to mention Rebates
Sort-WorksheetChildren $rvDoc
$patchedParts[$sheetPath["Revenue"]] = Get-XmlBytes $rvDoc
Write-Output "Patched Revenue sheet (added Col H Rebates, shifted H..Y -> I..Z)"

# 1e. Shift external Revenue! refs in workbook.xml definedNames
foreach ($dn in $wbDoc.SelectNodes("//m:definedNames/m:definedName", $wbNsm)) {
  if ($dn.InnerText -match 'Revenue!') {
    $dn.InnerText = Shift-ExtRev $dn.InnerText 8
  }
}

# 1f. Shift external Revenue! refs in every sheet that contains them (fast string check first)
$otherRevSheets = @("Setup","Costs","Critical Path","Loans","GL Codes","Gantt","Stage Summary","Calc","Budget Lines")
foreach ($sn in $otherRevSheets) {
  $sp = $sheetPath[$sn]
  $sr = New-Object System.IO.StreamReader($srcZip.GetEntry($sp).Open(), [System.Text.Encoding]::UTF8)
  $raw = $sr.ReadToEnd(); $sr.Close()
  $shifted = Shift-ExtRev $raw 8
  if ($sn -eq "Calc") {
    # Also update Calc!E10:E59 and E60:E109 to deduct Revenue!H (Rebates)
    $cDoc = New-Object System.Xml.XmlDocument
    $cDoc.PreserveWhitespace = $true
    $cDoc.LoadXml($shifted)
    for ($s = 1; $s -le 50; $s++) {
      $cRow = 9 + $s
      $rRow = 6 + $s
      Set-CellFormula $cDoc $cRow "E" ('IF(Revenue!D' + $rRow + '="Y",N(Revenue!E' + $rRow + ')*MAX(0,N(Revenue!G' + $rRow + ')-N(Revenue!H' + $rRow + ')),0)')
    }
    for ($sl = 1; $sl -le 50; $sl++) {
      $cRow = 59 + $sl
      $rRow = 61 + $sl
      Set-CellFormula $cDoc $cRow "E" ('IF(Revenue!D' + $rRow + '="Y",MAX(0,N(Revenue!G' + $rRow + ')-N(Revenue!H' + $rRow + '))*(1+IF(In_GSTTreat=GST_NONE,0,In_GSTRate)),0)')
    }
    $patchedParts[$sp] = Get-XmlBytes $cDoc
    Write-Output "Patched Calc (shifted Revenue! refs + wired Rebates in E10:E109)"
  } elseif ($sn -eq "Costs") {
    $coDoc = New-Object System.Xml.XmlDocument
    $coDoc.PreserveWhitespace = $true
    $coDoc.LoadXml($shifted)
    Set-CellText $coDoc 1 "V" "v39"
    Set-CellText $coDoc 870 "D" 'Tip: Enter negative amounts (e.g. -$15,000/lot, GST = N) for Infrastructure Credits (ICP) or reimbursements.' "152"
    Sort-WorksheetChildren $coDoc
    $patchedParts[$sp] = Get-XmlBytes $coDoc
    Write-Output "Patched Costs (shifted Revenue! refs, V1='v39', ICP credit tip)"
  } else {
    $patchedParts[$sp] = [System.Text.Encoding]::UTF8.GetBytes($shifted)
    Write-Output "Shifted Revenue! refs in $sn"
  }
}

# ==============================================================================
# PART 2: UPDATE USER GUIDE VERSION TO v39
# ==============================================================================
$ugDoc = Load-XmlFromZip $srcZip $sheetPath["User Guide"]
Set-CellText $ugDoc 2 "H" "v39  |  xFEASO"
Sort-WorksheetChildren $ugDoc
$patchedParts[$sheetPath["User Guide"]] = Get-XmlBytes $ugDoc

# ==============================================================================
# PART 3: CREATE NEW 'JV Waterfall' WORKSHEET (sheet26.xml)
# ==============================================================================
Write-Output "Building new 'JV Waterfall' worksheet (sheet26.xml)..."
$nfCurr = Add-NumFmt $stDoc '\$#,##0;\(\$#,##0\);"-"'
$nfCurrBlank = Add-NumFmt $stDoc '\$#,##0;\(\$#,##0\);""'
$nfPct1 = Add-NumFmt $stDoc '0.0%'
$nfMult = Add-NumFmt $stDoc '0.00"x"'

# Clean styles cloned from existing workbook palette (charcoal fillId=2, header fillId=3, cream fillId=4, mint fillId=75/total fillId=6)
$sBanner   = Clone-Xf $stDoc 58  -1 -1 -1 -1 "left" 0 1
$sSub      = Clone-Xf $stDoc 10  -1 -1  0 -1 "left" 1 1
$sSecHdr   = Clone-Xf $stDoc 32  -1  9  3 47 "left" 0 1
$sTblHdr   = Clone-Xf $stDoc 462 -1 -1 -1 -1 "center" 1 1
$sLbl      = Clone-Xf $stDoc 10  -1 -1 -1  1 "left" 0 1
$sLblB     = Clone-Xf $stDoc 477  0  2  6 35 "left" 0 1
$sInText   = Clone-Xf $stDoc 122  0 -1 -1 -1 "left" 0 0
$sInCtr    = Clone-Xf $stDoc 122  0 -1 -1 -1 "center" 0 0
$sInCurr   = Clone-Xf $stDoc 122 $nfCurr -1 -1 -1 "right" 0 0
$sInPct    = Clone-Xf $stDoc 122 $nfPct1 -1 -1 -1 "right" 0 0
$sValCurr  = Clone-Xf $stDoc 10  $nfCurr -1 -1  1 "right" 0 1
$sValPct   = Clone-Xf $stDoc 10  $nfPct1 -1 -1  1 "right" 0 1
$sValMult  = Clone-Xf $stDoc 10  $nfMult -1 -1  1 "right" 0 1
$sValCtr   = Clone-Xf $stDoc 10   0 -1 -1  1 "center" 0 1
$sTotCurr  = Clone-Xf $stDoc 477 $nfCurr -1 -1 -1 "right" 0 1
$sTotPct   = Clone-Xf $stDoc 477 $nfPct1 -1 -1 -1 "right" 0 1
$sTotMult  = Clone-Xf $stDoc 477 $nfMult -1 -1 -1 "right" 0 1
$sTotCtr   = Clone-Xf $stDoc 477  0 -1 -1 -1 "center" 0 1
$sEngHdr   = Clone-Xf $stDoc 462  1 -1 -1 -1 "center" 0 1
$sEngCurr  = Clone-Xf $stDoc 10  $nfCurrBlank -1 -1  0 "right" 0 1

$jvXml = New-Object System.Xml.XmlDocument
$jvDecl = $jvXml.CreateXmlDeclaration("1.0", "UTF-8", "yes")
[void]$jvXml.AppendChild($jvDecl)
$jvWs = $jvXml.CreateElement("worksheet", $NS_M)
$jvWs.SetAttribute("xmlns:r", $NS_R)
[void]$jvXml.AppendChild($jvWs)

$svs = $jvXml.CreateElement("sheetViews", $NS_M)
$sv = $jvXml.CreateElement("sheetView", $NS_M)
$sv.SetAttribute("showGridLines", "0")
$sv.SetAttribute("workbookViewId", "0")
[void]$svs.AppendChild($sv)
[void]$jvWs.AppendChild($svs)

$cols = $jvXml.CreateElement("cols", $NS_M)
foreach ($cd in @(
  @(1,1,2,0), @(2,2,34,0), @(3,3,4,0), @(4,4,22,0), @(5,5,19,0),
  @(6,6,19,0), @(7,7,19,0), @(8,8,24,0), @(9,9,3,1), @(10,10,3,1),
  @(11,250,12,1)
)) {
  $ce = $jvXml.CreateElement("col", $NS_M)
  $ce.SetAttribute("min", [string]$cd[0])
  $ce.SetAttribute("max", [string]$cd[1])
  $ce.SetAttribute("width", [string]$cd[2])
  $ce.SetAttribute("customWidth", "1")
  if ($cd[3] -eq 1) { $ce.SetAttribute("hidden", "1") }
  [void]$cols.AppendChild($ce)
}
[void]$jvWs.AppendChild($cols)

$sd = $jvXml.CreateElement("sheetData", $NS_M)
[void]$jvWs.AppendChild($sd)

# Pre-create Rows 1..64
$r1 = $jvXml.CreateElement("row", $NS_M); $r1.SetAttribute("r", "1"); $r1.SetAttribute("ht", "26"); $r1.SetAttribute("customHeight", "1"); [void]$sd.AppendChild($r1)
$r2 = $jvXml.CreateElement("row", $NS_M); $r2.SetAttribute("r", "2"); $r2.SetAttribute("ht", "28"); $r2.SetAttribute("customHeight", "1"); [void]$sd.AppendChild($r2)

# Banner & subtitle
for ($ci = 2; $ci -le 8; $ci++) { [void](Ensure-Cell $jvXml 1 (Idx-ToCol $ci) $sBanner) }
Set-CellText $jvXml 1 "B" "xFEASO - JV WATERFALL & LANDOWNER PDA" $sBanner
Set-CellText $jvXml 2 "B" "Downstream equity distribution model reading Funding!K442:IP444 (zero circularity). Toggle Mode (D5) between 2-Party Equity IRR Waterfall and Landowner PDA." $sSub

# Section 1: Structure & Assumptions
for ($ci = 2; $ci -le 8; $ci++) { [void](Ensure-Cell $jvXml 4 (Idx-ToCol $ci) $sSecHdr) }
Set-CellText $jvXml 4 "B" "1. STRUCTURE & COMMERCIAL ASSUMPTIONS" $sSecHdr

Set-CellText $jvXml 5 "B" "Waterfall Mode" $sLbl
Set-CellText $jvXml 5 "D" "Equity Waterfall" $sInCtr

Set-CellText $jvXml 6 "B" "Party A Name (LP / Landowner)" $sLbl
Set-CellText $jvXml 6 "D" "Capital Partner (LP)" $sInText
Set-CellText $jvXml 6 "E" "Party B Name (GP / Dev)" $sLbl
Set-CellText $jvXml 6 "G" "Developer (GP)" $sInText

Set-CellText $jvXml 7 "B" "Party A Cash Equity Split (%)" $sLbl
Set-CellNum $jvXml 7 "D" "0.8" $sInPct
Set-CellText $jvXml 7 "E" "Party B Cash Equity Split (%)" $sLbl
Set-CellFormula $jvXml 7 "G" "1-D7" $sValPct

Set-CellText $jvXml 8 "B" "DM Fee Basis" $sLbl
Set-CellText $jvXml 8 "D" "None" $sInCtr
Set-CellText $jvXml 8 "E" "DM Fee Rate (% or Fixed $)" $sLbl
Set-CellNum $jvXml 8 "G" "0" $sInCurr

Set-CellText $jvXml 9 "B" "Total DM Fee Payable ($)" $sLbl
Set-CellFormula $jvXml 9 "D" 'IF(D8="None",0,IF(D8="% of Net Revenue",Summary!H24*G8,IF(D8="% of Dev Costs",(Summary!H38-Summary!H27)*G8,G8)))' $sValCurr
Set-CellText $jvXml 9 "E" "(Paid to Party B first from cash)" $sLbl

Set-CellText $jvXml 10 "B" "EQUITY WATERFALL TIERS (IRR p.a. nominal)" $sSecHdr
Set-CellText $jvXml 10 "D" "Hurdle IRR" $sTblHdr
Set-CellText $jvXml 10 "F" "Party A %" $sTblHdr
Set-CellText $jvXml 10 "G" "Party B %" $sTblHdr

Set-CellText $jvXml 11 "B" "Tier 1 Preferred Return" $sLbl
Set-CellNum $jvXml 11 "D" "0.12" $sInPct
Set-CellFormula $jvXml 11 "F" "D7" $sValPct
Set-CellFormula $jvXml 11 "G" "1-F11" $sValPct

Set-CellText $jvXml 12 "B" "Tier 2 Promote Hurdle" $sLbl
Set-CellNum $jvXml 12 "D" "0.2" $sInPct
Set-CellNum $jvXml 12 "F" "0.7" $sInPct
Set-CellFormula $jvXml 12 "G" "1-F12" $sValPct

Set-CellText $jvXml 13 "B" "Tier 3 Residual Split" $sLbl
Set-CellText $jvXml 13 "D" "Above Tier 2" $sValCtr
Set-CellNum $jvXml 13 "F" "0.5" $sInPct
Set-CellFormula $jvXml 13 "G" "1-F13" $sValPct

Set-CellText $jvXml 14 "B" "LANDOWNER PDA ASSUMPTIONS" $sSecHdr
Set-CellText $jvXml 15 "B" "Agreed Land Value Credit ($)" $sLbl
Set-CellFormula $jvXml 15 "D" "Funding!E4" $sInCurr
Set-CellText $jvXml 15 "E" "Non-cash land contribution" $sLbl

Set-CellText $jvXml 16 "B" "Landowner Priority Floor ($)" $sLbl
Set-CellFormula $jvXml 16 "D" "D15" $sInCurr
Set-CellText $jvXml 16 "E" "Paid after Dev cash ROC" $sLbl

Set-CellText $jvXml 17 "B" "PDA Residual Profit Split (%)" $sLbl
Set-CellNum $jvXml 17 "D" "0.5" $sInPct
Set-CellText $jvXml 17 "E" "Party B Residual Split (%)" $sLbl
Set-CellFormula $jvXml 17 "G" "1-D17" $sValPct

# Section 2: Partner Returns & Reconciliation Summary
for ($ci = 2; $ci -le 8; $ci++) { [void](Ensure-Cell $jvXml 20 (Idx-ToCol $ci) $sSecHdr) }
Set-CellText $jvXml 20 "B" "2. PARTNER RETURNS & RECONCILIATION SUMMARY" $sSecHdr

Set-CellText $jvXml 21 "B" "Metric" $sTblHdr
Set-CellText $jvXml 21 "E" "Whole Project" $sTblHdr
Set-CellFormula $jvXml 21 "F" "D6" $sTblHdr
Set-CellFormula $jvXml 21 "G" "G6" $sTblHdr
Set-CellText $jvXml 21 "H" "Notes" $sTblHdr

$sumRows = @(
  @(22, "Cash Equity Contributed ($)",     'Funding!E24',       'SUM(K42:IP42)', 'SUM(K43:IP43)', "Cash equity from Funding", $sValCurr),
  @(23, "Land Value Credit (PDA Only) ($)",'IF(D5="Landowner PDA",D15,0)', 'E23', '0', "Non-cash land basis", $sValCurr),
  @(24, "Development Mgmt Fee ($)",        'SUM(K44:IP44)',     '0',             'SUM(K44:IP44)', "Drawn first from cash", $sValCurr),
  @(25, "Return of Cash Capital ($)",      'F25+G25',           'SUM(K52:IP52)', 'SUM(K53:IP53)', "Tier 0", $sValCurr),
  @(26, "Tier 1 Pref / Land Priority ($)", 'F26+G26',           'SUM(K54:IP54)', 'SUM(K55:IP55)', "Pref hurdle or PDA floor", $sValCurr),
  @(27, "Tier 2 Promote / Split ($)",      'F27+G27',           'SUM(K56:IP56)', 'SUM(K57:IP57)', "Promote band", $sValCurr),
  @(28, "Tier 3 Residual / Profit Share ($)",'F28+G28',         'SUM(K58:IP58)', 'SUM(K59:IP59)', "Residual share", $sValCurr),
  @(29, "TOTAL DISTRIBUTIONS & FEES ($)",  'SUM(E25:E28)+E24',  'SUM(F25:F28)+F24', 'SUM(G25:G28)+G24', "Equals Funding!I443", $sTotCurr),
  @(30, "NET ECONOMIC PROFIT ($)",         'E29-E22-E23',       'F29-F22-F23',   'G29-G22-G23',   "After land credit & equity", $sTotCurr)
)
foreach ($sr in $sumRows) {
  $rn = $sr[0]; $lbl = $sr[1]; $st = $sr[6]
  $lblSt = if ($rn -ge 29) { $sLblB } else { $sLbl }
  Set-CellText $jvXml $rn "B" $lbl $lblSt
  Set-CellFormula $jvXml $rn "E" $sr[2] $st
  Set-CellFormula $jvXml $rn "F" $sr[3] $st
  Set-CellFormula $jvXml $rn "G" $sr[4] $st
  Set-CellText $jvXml $rn "H" $sr[5] $sLbl
}

Set-CellText $jvXml 31 "B" "Share of Total Profit (%)" $sLbl
Set-CellNum $jvXml 31 "E" "1" $sValPct
Set-CellFormula $jvXml 31 "F" 'IF(E30=0,0,F30/E30)' $sValPct
Set-CellFormula $jvXml 31 "G" 'IF(E30=0,0,G30/E30)' $sValPct

Set-CellText $jvXml 32 "B" "Equity Multiple (EMx)" $sLbl
Set-CellFormula $jvXml 32 "E" 'IF(E22+E23=0,0,E29/(E22+E23))' $sValMult
Set-CellFormula $jvXml 32 "F" 'IF(F22+F23=0,0,F29/(F22+F23))' $sValMult
Set-CellFormula $jvXml 32 "G" 'IF(G22+G23=0,0,G29/(G22+G23))' $sValMult

Set-CellText $jvXml 33 "B" "Equity IRR (% p.a. nominal)" $sLblB
Set-CellFormula $jvXml 33 "E" 'Funding!E21' $sTotPct
Set-CellFormula $jvXml 33 "F" 'IFERROR(12*IRR(K62:IP62,0.01),IFERROR(12*IRR(K62:IP62,-0.02),"n/a"))' $sTotPct
Set-CellFormula $jvXml 33 "G" 'IFERROR(12*IRR(K63:IP63,0.01),IFERROR(12*IRR(K63:IP63,-0.02),"n/a"))' $sTotPct

Set-CellText $jvXml 34 "B" "RECONCILIATION CHECK" $sLblB
Set-CellFormula $jvXml 34 "E" 'IF(ABS((F30+G30)-E30)<1,"RECONCILED","CHECK DIFF")' $sTotCtr
Set-CellFormula $jvXml 34 "F" 'F30+G30-E30' $sTotCurr
Set-CellText $jvXml 34 "H" 'Should always be $0' $sLbl

# Engine Rows 39..63 (Cols K..IP = 240 months, hidden beyond In_Horizon via app.js)
Set-CellText $jvXml 38 "B" "MONTHLY WATERFALL ENGINE (HIDDEN)" $sSecHdr
Set-CellNum $jvXml 44 "J" "0" $sEngCurr
Set-CellNum $jvXml 46 "J" "0" $sEngCurr
Set-CellNum $jvXml 47 "J" "0" $sEngCurr
Set-CellNum $jvXml 48 "J" "0" $sEngCurr
Set-CellNum $jvXml 49 "J" "0" $sEngCurr
Set-CellNum $jvXml 50 "J" "0" $sEngCurr

for ($m = 1; $m -le 240; $m++) {
  $colIdx = 10 + $m
  $cl = Idx-ToCol $colIdx
  $prev = Idx-ToCol ($colIdx - 1)
  Set-CellNum $jvXml 39 $cl ([string]$m) $sEngHdr
  Set-CellFormula $jvXml 40 $cl ("Funding!${cl}442") $sEngCurr
  Set-CellFormula $jvXml 41 $cl ("Funding!${cl}443") $sEngCurr
  Set-CellFormula $jvXml 42 $cl ('IF($D$5="Landowner PDA",0,$D$7*' + $cl + '40)') $sEngCurr
  Set-CellFormula $jvXml 43 $cl ('IF($D$5="Landowner PDA",' + $cl + '40,$G$7*' + $cl + '40)') $sEngCurr
  Set-CellFormula $jvXml 44 $cl ('MIN(' + $cl + '41,MAX(0,$D$9-SUM($J44:' + $prev + '44)))') $sEngCurr
  Set-CellFormula $jvXml 45 $cl ($cl + '41-' + $cl + '44') $sEngCurr
  Set-CellFormula $jvXml 46 $cl ('MAX(0,N(' + $prev + '46)+' + $cl + '42-' + $cl + '52)') $sEngCurr
  Set-CellFormula $jvXml 47 $cl ('MAX(0,N(' + $prev + '47)+' + $cl + '43-' + $cl + '53)') $sEngCurr
  Set-CellFormula $jvXml 48 $cl ('MAX(0,N(' + $prev + '48)*(1+$D$11/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55)') $sEngCurr
  Set-CellFormula $jvXml 49 $cl ('MAX(0,N(' + $prev + '49)*(1+$D$12/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55-' + $cl + '56-' + $cl + '57)') $sEngCurr
  Set-CellFormula $jvXml 50 $cl ('MAX(0,IF(' + $cl + '$39=1,$D$16,N(' + $prev + '50))-IF($D$5="Landowner PDA",' + $cl + '54,0))') $sEngCurr
  Set-CellFormula $jvXml 52 $cl ('IF($D$5="Landowner PDA",0,MIN(N(' + $prev + '46)+' + $cl + '42,' + $cl + '45*IF((N(' + $prev + '46)+' + $cl + '42+N(' + $prev + '47)+' + $cl + '43)=0,0,(N(' + $prev + '46)+' + $cl + '42)/(N(' + $prev + '46)+' + $cl + '42+N(' + $prev + '47)+' + $cl + '43))))') $sEngCurr
  Set-CellFormula $jvXml 53 $cl ('IF($D$5="Landowner PDA",MIN(N(' + $prev + '47)+' + $cl + '43,' + $cl + '45),MIN(N(' + $prev + '47)+' + $cl + '43,' + $cl + '45-' + $cl + '52))') $sEngCurr
  Set-CellFormula $jvXml 54 $cl ('IF($D$5="Landowner PDA",MIN(IF(' + $cl + '$39=1,$D$16,N(' + $prev + '50)),MAX(0,' + $cl + '45-' + $cl + '53)),$F$11*MIN(MAX(0,N(' + $prev + '48)*(1+$D$11/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53),MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53)))') $sEngCurr
  Set-CellFormula $jvXml 55 $cl ('IF($D$5="Landowner PDA",0,$G$11*MIN(MAX(0,N(' + $prev + '48)*(1+$D$11/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53),MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53)))') $sEngCurr
  Set-CellFormula $jvXml 56 $cl ('IF($D$5="Landowner PDA",0,$F$12*MIN(MAX(0,N(' + $prev + '49)*(1+$D$12/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55),MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55)))') $sEngCurr
  Set-CellFormula $jvXml 57 $cl ('IF($D$5="Landowner PDA",0,$G$12*MIN(MAX(0,N(' + $prev + '49)*(1+$D$12/12)+' + $cl + '40-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55),MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55)))') $sEngCurr
  Set-CellFormula $jvXml 58 $cl ('IF($D$5="Landowner PDA",$D$17*MAX(0,' + $cl + '45-' + $cl + '53-' + $cl + '54),$F$13*MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55-' + $cl + '56-' + $cl + '57))') $sEngCurr
  Set-CellFormula $jvXml 59 $cl ('IF($D$5="Landowner PDA",$G$17*MAX(0,' + $cl + '45-' + $cl + '53-' + $cl + '54),$G$13*MAX(0,' + $cl + '45-' + $cl + '52-' + $cl + '53-' + $cl + '54-' + $cl + '55-' + $cl + '56-' + $cl + '57))') $sEngCurr
  Set-CellFormula $jvXml 62 $cl ($cl + '52+' + $cl + '54+' + $cl + '56+' + $cl + '58-' + $cl + '42-IF(AND($D$5="Landowner PDA",' + $cl + '$39=1),$D$15,0)') $sEngCurr
  Set-CellFormula $jvXml 63 $cl ($cl + '44+' + $cl + '53+' + $cl + '55+' + $cl + '57+' + $cl + '59-' + $cl + '43') $sEngCurr
}

# Merge cells on JV Waterfall (strict CT_Worksheet order)
$mcs = $jvXml.CreateElement("mergeCells", $NS_M)
foreach ($mref in @("B1:H1","B2:H2","B4:H4","B10:C10","B14:H14","B20:H20","B21:D21","B38:H38")) {
  $me = $jvXml.CreateElement("mergeCell", $NS_M)
  $me.SetAttribute("ref", $mref)
  [void]$mcs.AppendChild($me)
}
$mcs.SetAttribute("count", "8")
[void]$jvWs.AppendChild($mcs)

# Data validations on D5 & D8
$dvs = $jvXml.CreateElement("dataValidations", $NS_M)
$dvs.SetAttribute("count", "2")
$dv1 = $jvXml.CreateElement("dataValidation", $NS_M)
$dv1.SetAttribute("type", "list"); $dv1.SetAttribute("allowBlank", "0"); $dv1.SetAttribute("showErrorMessage", "1"); $dv1.SetAttribute("sqref", "D5")
$f1a = $jvXml.CreateElement("formula1", $NS_M); $f1a.InnerText = '"Equity Waterfall,Landowner PDA"'; [void]$dv1.AppendChild($f1a)
[void]$dvs.AppendChild($dv1)
$dv2 = $jvXml.CreateElement("dataValidation", $NS_M)
$dv2.SetAttribute("type", "list"); $dv2.SetAttribute("allowBlank", "0"); $dv2.SetAttribute("showErrorMessage", "1"); $dv2.SetAttribute("sqref", "D8")
$f1b = $jvXml.CreateElement("formula1", $NS_M); $f1b.InnerText = '"None,% of Net Revenue,% of Dev Costs,Fixed ($)"'; [void]$dv2.AppendChild($f1b)
[void]$dvs.AppendChild($dv2)
[void]$jvWs.AppendChild($dvs)

$hf = $jvXml.CreateElement("headerFooter", $NS_M)
$of = $jvXml.CreateElement("oddFooter", $NS_M); $of.InnerText = "&L&8xFEASO v39  |  &F&R&8Page &P of &N"; [void]$hf.AppendChild($of)
[void]$jvWs.AppendChild($hf)

Sort-SheetRows $jvXml
Sort-WorksheetChildren $jvXml
$newSheetPath = "xl/worksheets/sheet26.xml"
$patchedParts[$newSheetPath] = Get-XmlBytes $jvXml

# Register sheet26.xml in [Content_Types].xml, workbook.xml.rels, workbook.xml
$ctNsm = New-Object System.Xml.XmlNamespaceManager($ctDoc.NameTable)
$ctNsm.AddNamespace("ct", "http://schemas.openxmlformats.org/package/2006/content-types")
$ov = $ctDoc.CreateElement("Override", "http://schemas.openxmlformats.org/package/2006/content-types")
$ov.SetAttribute("PartName", "/xl/worksheets/sheet26.xml")
$ov.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
[void]$ctDoc.DocumentElement.AppendChild($ov)
$patchedParts["[Content_Types].xml"] = Get-XmlBytes $ctDoc

$newRel = $relsDoc.CreateElement("Relationship", "http://schemas.openxmlformats.org/package/2006/relationships")
$newRel.SetAttribute("Id", "rId29")
$newRel.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
$newRel.SetAttribute("Target", "worksheets/sheet26.xml")
[void]$relsDoc.DocumentElement.AppendChild($newRel)
$patchedParts["xl/_rels/workbook.xml.rels"] = Get-XmlBytes $relsDoc

$sheetsEl = $wbDoc.SelectSingleNode("//m:sheets", $wbNsm)
$ssNode = $sheetsEl.SelectSingleNode("m:sheet[@name='Stage Summary']", $wbNsm)
$newSheetNode = $wbDoc.CreateElement("sheet", $NS_M)
$newSheetNode.SetAttribute("name", "JV Waterfall")
$newSheetNode.SetAttribute("sheetId", "26")
$rAttr = $wbDoc.CreateAttribute("r", "id", $NS_R)
$rAttr.Value = "rId29"
[void]$newSheetNode.Attributes.Append($rAttr)
if ($null -ne $ssNode) { [void]$sheetsEl.InsertAfter($newSheetNode, $ssNode) } else { [void]$sheetsEl.AppendChild($newSheetNode) }

$dnsEl = $wbDoc.SelectSingleNode("//m:definedNames", $wbNsm)
$dnJv = $wbDoc.CreateElement("definedName", $NS_M)
$dnJv.SetAttribute("name", "JV_Mode")
$dnJv.InnerText = "'JV Waterfall'!`$D`$5"
[void]$dnsEl.AppendChild($dnJv)
$patchedParts["xl/workbook.xml"] = Get-XmlBytes $wbDoc

$patchedParts["xl/styles.xml"] = Get-XmlBytes $stDoc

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
# Add new sheet26.xml
$ne26 = $dstZip.CreateEntry($newSheetPath, [System.IO.Compression.CompressionLevel]::Optimal)
$ds26 = $ne26.Open()
$b26 = $patchedParts[$newSheetPath]
$ds26.Write($b26, 0, $b26.Length)
$ds26.Close()

$dstZip.Dispose(); $outFs.Close()
$srcZip.Dispose(); $inFs.Close()
Write-Output "SUCCESS: Wrote $OutPath"
