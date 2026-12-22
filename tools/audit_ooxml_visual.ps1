param(
  [Parameter(Mandatory=$true)][string]$XlsxPath,
  [string]$SiteDir = ".",
  [string]$OutReportPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression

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

$CANVAS_FILLS = @("", "00000000", "FFFFFFFF", "FFF0F0ED", "FF000000")
$LIVE_HIDDEN_SHEETS = @("Actuals", "Cost Report")

function Col-ToIdx([string]$col) {
  $n = 0
  foreach ($ch in $col.ToUpper().ToCharArray()) {
    $n = $n * 26 + ([int]$ch - 64)
  }
  return $n
}

function Idx-ToCol([int]$idx) {
  $out = ""
  $n = $idx
  while ($n -gt 0) {
    $rem = ($n - 1) % 26
    $out = [char](65 + $rem) + $out
    $n = [math]::Floor(($n - 1) / 26)
  }
  return $out
}

function Parse-CellRef([string]$ref) {
  if ($ref -match '^([A-Z]+)(\d+)$') {
    return @((Col-ToIdx $Matches[1]), [int]$Matches[2])
  }
  return @($null, $null)
}

function Get-SharedStrings($zip) {
  $list = New-Object System.Collections.Generic.List[string]
  $e = $zip.GetEntry("xl/sharedStrings.xml")
  if ($null -eq $e) { return @{ List = $list; UniqueCount = -1 } }
  $sr = New-Object System.IO.StreamReader($e.Open())
  $xml = [xml]$sr.ReadToEnd()
  $sr.Close()
  $uAttr = $xml.sst.GetAttribute("uniqueCount")
  $uCount = if ($uAttr) { [int]$uAttr } else { -1 }
  $nsm = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
  $nsm.AddNamespace("m", $NS_M)
  foreach ($si in $xml.SelectNodes("//m:si", $nsm)) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($t in $si.SelectNodes(".//m:t", $nsm)) {
      [void]$sb.Append($t.InnerText)
    }
    $list.Add($sb.ToString())
  }
  return @{ List = $list; UniqueCount = $uCount }
}

function Check-JsBalance([string]$filePath) {
  $src = [System.IO.File]::ReadAllText($filePath)
  $len = $src.Length
  $stack = New-Object System.Collections.Generic.Stack[char]
  $i = 0
  $state = "code"
  $line = 1
  $prevSig = ""
  while ($i -lt $len) {
    $ch = $src[$i]
    $nxt = if ($i + 1 -lt $len) { $src[$i + 1] } else { [char]0 }
    if ($ch -eq "`n") { $line++ }
    if ($state -eq "code") {
      if ($ch -eq '/' -and $nxt -eq '/') { $state = "slc"; $i += 2; continue }
      if ($ch -eq '/' -and $nxt -eq '*') { $state = "mlc"; $i += 2; continue }
      if ($ch -eq "'") { $state = "sq"; $i++; continue }
      if ($ch -eq '"') { $state = "dq"; $i++; continue }
      if ($ch -eq '`') { $state = "bt"; $i++; continue }
      if ($ch -eq '/' -and ($prevSig -eq '' -or "(=,:[!&|?;{+-*%~^<>".IndexOf($prevSig) -ge 0)) {
        $state = "rx"; $i++; continue
      }
      if ($ch -eq '(' -or $ch -eq '[' -or $ch -eq '{') { $stack.Push($ch) }
      elseif ($ch -eq ')' -or $ch -eq ']' -or $ch -eq '}') {
        if ($stack.Count -eq 0) { return "Extra '$ch' at line $line" }
        $top = $stack.Pop()
        $ok = ($top -eq '(' -and $ch -eq ')') -or ($top -eq '[' -and $ch -eq ']') -or ($top -eq '{' -and $ch -eq '}')
        if (-not $ok) { return "Mismatch '$top' vs '$ch' at line $line" }
      }
      if (-not [char]::IsWhiteSpace($ch)) { $prevSig = [string]$ch }
    } elseif ($state -eq "slc") {
      if ($ch -eq "`n") { $state = "code" }
    } elseif ($state -eq "mlc") {
      if ($ch -eq '*' -and $nxt -eq '/') { $state = "code"; $i += 2; continue }
    } elseif ($state -eq "sq") {
      if ($ch -eq '\') { $i += 2; continue }
      if ($ch -eq "'") { $state = "code"; $prevSig = "x" }
    } elseif ($state -eq "dq") {
      if ($ch -eq '\') { $i += 2; continue }
      if ($ch -eq '"') { $state = "code"; $prevSig = "x" }
    } elseif ($state -eq "bt") {
      if ($ch -eq '\') { $i += 2; continue }
      if ($ch -eq '`') { $state = "code"; $prevSig = "x" }
    } elseif ($state -eq "rx") {
      if ($ch -eq '\') { $i += 2; continue }
      if ($ch -eq '[') { $state = "rxcc" }
      elseif ($ch -eq '/') { $state = "code"; $prevSig = "x" }
      elseif ($ch -eq "`n") { $state = "code" }
    } elseif ($state -eq "rxcc") {
      if ($ch -eq '\') { $i += 2; continue }
      if ($ch -eq ']') { $state = "rx" }
    }
    $i++
  }
  if ($stack.Count -gt 0) { return "Unclosed '$($stack.Peek())' at EOF" }
  return "OK"
}

$fullXlsx = (Resolve-Path $XlsxPath).Path
$errors = New-Object System.Collections.Generic.List[string]
$warnings = New-Object System.Collections.Generic.List[string]
$passes = New-Object System.Collections.Generic.List[string]
$findingsBySheet = @{}

function Add-Finding([string]$sheet, [string]$severity, [string]$msg) {
  if (-not $findingsBySheet.ContainsKey($sheet)) {
    $findingsBySheet[$sheet] = New-Object System.Collections.Generic.List[string]
  }
  $findingsBySheet[$sheet].Add("[$severity] $msg")
  if ($severity -eq "ERROR") { $errors.Add("$sheet : $msg") }
  else { $warnings.Add("$sheet : $msg") }
}

$fs = New-Object System.IO.FileStream($fullXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)

try {
  # 1. XML & .rels well-formedness
  $xmlCount = 0
  foreach ($entry in $zip.Entries) {
    if ($entry.FullName -match '\.(xml|rels)$') {
      $xmlCount++
      try {
        $sr = New-Object System.IO.StreamReader($entry.Open())
        $null = [xml]$sr.ReadToEnd()
        $sr.Close()
      } catch {
        $errors.Add("Malformed XML: $($entry.FullName) -> $($_.Exception.Message)")
      }
    }
  }
  $passes.Add("Parsed $xmlCount XML/.rels parts")

  # 2. SharedStrings check
  $ssObj = Get-SharedStrings $zip
  $sst = $ssObj.List
  if ($ssObj.UniqueCount -ge 0 -and $ssObj.UniqueCount -ne $sst.Count) {
    $errors.Add("sharedStrings.xml uniqueCount=$($ssObj.UniqueCount) != actual $($sst.Count)")
  } else {
    $passes.Add("sharedStrings.xml uniqueCount=$($sst.Count) OK")
  }

  # 3. styles.xml counts & style metadata
  $sr = New-Object System.IO.StreamReader($zip.GetEntry("xl/styles.xml").Open())
  [xml]$stXml = $sr.ReadToEnd(); $sr.Close()
  $stNsm = New-Object System.Xml.XmlNamespaceManager($stXml.NameTable)
  $stNsm.AddNamespace("m", $NS_M)

  $stylePairs = @(
    @("fonts", "font"), @("fills", "fill"), @("borders", "border"),
    @("cellXfs", "xf"), @("dxfs", "dxf")
  )
  foreach ($p in $stylePairs) {
    $parent = $stXml.SelectSingleNode("//m:styleSheet/m:$($p[0])", $stNsm)
    if ($null -ne $parent) {
      $cntAttr = $parent.GetAttribute("count")
      $actual = $parent.SelectNodes("m:$($p[1])", $stNsm).Count
      if ($cntAttr -and ([int]$cntAttr -ne $actual)) {
        $errors.Add("styles.xml $($p[0]) count=$cntAttr != actual $actual")
      }
    }
  }

  $fonts = @($stXml.SelectNodes("//m:styleSheet/m:fonts/m:font", $stNsm))
  $fills = @($stXml.SelectNodes("//m:styleSheet/m:fills/m:fill", $stNsm))
  $borders = @($stXml.SelectNodes("//m:styleSheet/m:borders/m:border", $stNsm))
  $xfs = @($stXml.SelectNodes("//m:styleSheet/m:cellXfs/m:xf", $stNsm))
  $xfCount = $xfs.Count

  # Build custom numFmt map
  $numFmts = @{ 0 = "General"; 1 = "0"; 2 = "0.00"; 3 = "#,##0"; 4 = "#,##0.00"; 9 = "0%"; 10 = "0.00%"; 14 = "date"; 15 = "d-mmm-yy"; 16 = "d-mmm"; 17 = "mmm-yy" }
  $nfNodes = $stXml.SelectNodes("//m:styleSheet/m:numFmts/m:numFmt", $stNsm)
  if ($nfNodes) {
    foreach ($nf in $nfNodes) {
      $numFmts[[int]$nf.GetAttribute("numFmtId")] = $nf.GetAttribute("formatCode")
    }
  }

  $xfMeta = New-Object object[] $xfCount
  for ($xi = 0; $xi -lt $xfCount; $xi++) {
    $xf = $xfs[$xi]
    $al = $xf.SelectSingleNode("m:alignment", $stNsm)
    $wrap = ($null -ne $al -and $al.GetAttribute("wrapText") -eq "1")
    $bId = [int]($(if ($xf.GetAttribute("borderId")) { $xf.GetAttribute("borderId") } else { "0" }))
    $rMed = $false
    if ($bId -lt $borders.Count) {
      $rEl = $borders[$bId].SelectSingleNode("m:right", $stNsm)
      $rMed = ($null -ne $rEl -and $rEl.GetAttribute("style") -eq "medium")
    }
    $flId = [int]($(if ($xf.GetAttribute("fillId")) { $xf.GetAttribute("fillId") } else { "0" }))
    $fillRgb = ""
    if ($flId -lt $fills.Count) {
      $pf = $fills[$flId].SelectSingleNode("m:patternFill", $stNsm)
      if ($null -ne $pf -and $pf.GetAttribute("patternType") -eq "solid") {
        $fg = $pf.SelectSingleNode("m:fgColor", $stNsm)
        if ($null -ne $fg) { $fillRgb = $fg.GetAttribute("rgb") }
      }
    }
    $fnId = [int]($(if ($xf.GetAttribute("fontId")) { $xf.GetAttribute("fontId") } else { "0" }))
    $fontName = ""; $fontSize = 0; $isBold = $false
    if ($fnId -lt $fonts.Count) {
      $fnNode = $fonts[$fnId].SelectSingleNode("m:name", $stNsm)
      $szNode = $fonts[$fnId].SelectSingleNode("m:sz", $stNsm)
      $bdNode = $fonts[$fnId].SelectSingleNode("m:b", $stNsm)
      if ($fnNode) { $fontName = $fnNode.GetAttribute("val") }
      if ($szNode) { $fontSize = [double]$szNode.GetAttribute("val") }
      $isBold = ($null -ne $bdNode)
    }
    $nfId = [int]($(if ($xf.GetAttribute("numFmtId")) { $xf.GetAttribute("numFmtId") } else { "0" }))
    $nfCode = if ($numFmts.ContainsKey($nfId)) { $numFmts[$nfId] } else { "id:$nfId" }
    $xfMeta[$xi] = [PSCustomObject]@{
      Wrap = $wrap; RightMed = $rMed; FillRgb = $fillRgb
      FontName = $fontName; FontSize = $fontSize; Bold = $isBold
      NumFmtId = $nfId; NumFmtCode = $nfCode
    }
  }
  $passes.Add("styles.xml counts OK (fonts=$($fonts.Count), fills=$($fills.Count), borders=$($borders.Count), cellXfs=$xfCount)")

  # 4. Inspect workbook & all 25 sheets
  $sr = New-Object System.IO.StreamReader($zip.GetEntry("xl/workbook.xml").Open())
  [xml]$wbXml = $sr.ReadToEnd(); $sr.Close()
  $sr = New-Object System.IO.StreamReader($zip.GetEntry("xl/_rels/workbook.xml.rels").Open())
  [xml]$relsXml = $sr.ReadToEnd(); $sr.Close()
  $rmap = @{}
  foreach ($rel in $relsXml.Relationships.Relationship) { $rmap[$rel.Id] = $rel.Target }

  $wbNsm = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
  $wbNsm.AddNamespace("m", $NS_M)
  $wbNsm.AddNamespace("r", $NS_R)

  $sheetNodes = $wbXml.SelectNodes("//m:sheets/m:sheet", $wbNsm)
  $sheetCount = 0
  $structuralErrs = 0

  foreach ($sNode in $sheetNodes) {
    $sheetCount++
    $sname = $sNode.GetAttribute("name")
    $sstate = $sNode.GetAttribute("state")
    $rid = $sNode.GetAttribute("id", $NS_R)
    $spath = "xl/" + $rmap[$rid].TrimStart("/")
    $entry = $zip.GetEntry($spath)
    if ($null -eq $entry) {
      Add-Finding $sname "ERROR" "Missing sheet XML part: $spath"
      $structuralErrs++
      continue
    }

    $sr = New-Object System.IO.StreamReader($entry.Open())
    $rawText = $sr.ReadToEnd()
    $sr.Close()

    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml($rawText)
    $ws = $doc.DocumentElement
    $wsNsm = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $wsNsm.AddNamespace("m", $NS_M)

    # 4a. Strict CT_Worksheet child element order
    $lastIdx = -1
    $orderBad = $false
    foreach ($child in $ws.ChildNodes) {
      if ($child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
      $ln = $child.LocalName
      if ($ORDER_INDEX.ContainsKey($ln)) {
        $idx = $ORDER_INDEX[$ln]
        if ($idx -lt $lastIdx) {
          Add-Finding $sname "ERROR" "CT_Worksheet child out of order: <$ln>"
          $orderBad = $true; $structuralErrs++
        }
        $lastIdx = $idx
      }
    }

    # 4b. sheetProtection objects="1"
    $protNode = $ws.SelectSingleNode("m:sheetProtection", $wsNsm)
    if ($null -ne $protNode -and $protNode.GetAttribute("objects") -eq "1") {
      Add-Finding $sname "ERROR" "sheetProtection has objects='1' (disables Add-ins ribbon button)"
      $structuralErrs++
    }

    # 4c. Unprefixed ISFORMULA(
    if ($rawText -match '(?<!_xlfn\.)\bISFORMULA\(') {
      Add-Finding $sname "ERROR" "Unprefixed ISFORMULA( detected (must be _xlfn.ISFORMULA()"
      $structuralErrs++
    }

    # 4d. Check visible + live sheets deeply
    $isAuditTarget = ($sstate -ne "hidden" -and $sstate -ne "veryHidden") -or ($LIVE_HIDDEN_SHEETS -contains $sname)

    # Build col width/hidden map
    $colWidth = @{}
    $colHidden = @{}
    foreach ($colEl in $ws.SelectNodes("m:cols/m:col", $wsNsm)) {
      $mn = [int]$colEl.GetAttribute("min")
      $mx = [int]$colEl.GetAttribute("max")
      $wStr = $colEl.GetAttribute("width")
      $w = if ($wStr) { [double]$wStr } else { 9.0 }
      $hid = ($colEl.GetAttribute("hidden") -eq "1")
      $cap = [math]::Min($mx, 260)
      for ($ci = $mn; $ci -le $cap; $ci++) {
        $colWidth[$ci] = $w
        $colHidden[$ci] = $hid
      }
    }

    # Merge ranges
    $mergedStarts = @{}
    foreach ($mc in $ws.SelectNodes("m:mergeCells/m:mergeCell", $wsNsm)) {
      $mref = $mc.GetAttribute("ref")
      if ($mref -match '^([A-Z]+)(\d+):([A-Z]+)(\d+)$') {
        $c1 = Col-ToIdx $Matches[1]; $r1 = [int]$Matches[2]
        $c2 = Col-ToIdx $Matches[3]; $r2 = [int]$Matches[4]
        if ($c2 -gt $c1) { $mergedStarts["$c1,$r1"] = @($c2, $r2) }
      }
    }

    # Data validation sanity checks (on audit targets)
    if ($isAuditTarget) {
      foreach ($dv in $ws.SelectNodes("m:dataValidations/m:dataValidation", $wsNsm)) {
        $sqref = $dv.GetAttribute("sqref")
        $errTxt = $dv.GetAttribute("error")
        $f1El = $dv.SelectSingleNode("m:formula1", $wsNsm)
        $f2El = $dv.SelectSingleNode("m:formula2", $wsNsm)
        $f1 = if ($f1El) { $f1El.InnerText } else { "" }
        $f2 = if ($f2El) { $f2El.InnerText } else { "" }
        if ($errTxt -match '0[^\d]+20' -and $f2 -eq "50") {
          Add-Finding $sname "WARN" "DV mismatch at ${sqref}: error text says '$errTxt' but max formula2=50"
        }
        if ($f1 -match 'D5<=180' -and $errTxt -match '240') {
          Add-Finding $sname "WARN" "DV mismatch at ${sqref}: formula caps at 180 but error says 240 ('$errTxt')"
        }
        if ($errTxt -match 'NH Feaso|VBA|Setup.*Project Mode') {
          Add-Finding $sname "WARN" "Stale DV error text at ${sqref}: '$errTxt'"
        }
      }
    }

    # Row/cell scan
    $seenAddrs = New-Object 'System.Collections.Generic.HashSet[string]'
    $dupCount = 0
    $oobStyles = 0
    $rightEdgeHidden = New-Object 'System.Collections.Generic.HashSet[string]'
    $nhFeasoHits = New-Object System.Collections.Generic.List[string]
    $vbaHits = New-Object System.Collections.Generic.List[string]
    $clipHits = New-Object System.Collections.Generic.List[string]
    $mergeBorderHits = New-Object System.Collections.Generic.List[string]
    $spillHits = New-Object System.Collections.Generic.List[string]
    $zeroCurrHits = New-Object System.Collections.Generic.List[string]
    $fontCounts = @{}
    $narrowHeaderHits = New-Object System.Collections.Generic.List[string]
    $maxRightMedCol = 0

    $rowNodes = $ws.SelectNodes("m:sheetData/m:row", $wsNsm)
    foreach ($rEl in $rowNodes) {
      $rn = [int]$rEl.GetAttribute("r")
      $rHidden = ($rEl.GetAttribute("hidden") -eq "1")
      $rHt = if ($rEl.GetAttribute("customHeight") -eq "1" -and $rEl.GetAttribute("ht")) { [double]$rEl.GetAttribute("ht") } else { $null }

      foreach ($cEl in $rEl.SelectNodes("m:c", $wsNsm)) {
        $addr = $cEl.GetAttribute("r")
        if (-not $seenAddrs.Add($addr)) { $dupCount++ }
        $sAttr = $cEl.GetAttribute("s")
        $sIdx = if ($sAttr) { [int]$sAttr } else { -1 }
        if ($sIdx -ge $xfCount) { $oobStyles++ }

        if (-not $isAuditTarget -or $rHidden) { continue }
        # Skip massive empty tail rows on Lots for visual checks
        if ($sname -eq "Lots" -and $rn -gt 100) { continue }

        $rc = Parse-CellRef $addr
        $ci = $rc[0]
        if ($null -eq $ci) { continue }
        if ($colHidden.ContainsKey($ci) -and $colHidden[$ci]) { continue }

        $meta = if ($sIdx -ge 0 -and $sIdx -lt $xfCount) { $xfMeta[$sIdx] } else { $null }
        $tAttr = $cEl.GetAttribute("t")
        $fEl = $cEl.SelectSingleNode("m:f", $wsNsm)
        $vEl = $cEl.SelectSingleNode("m:v", $wsNsm)
        $txt = ""
        if ($null -eq $fEl -and $null -ne $vEl) {
          if ($tAttr -eq "s") {
            $siIdx = [int]$vEl.InnerText
            if ($siIdx -ge 0 -and $siIdx -lt $sst.Count) { $txt = $sst[$siIdx] }
          } else {
            $txt = $vEl.InnerText
          }
        }

        if ($txt -ne "") {
          if ($txt -match 'NH\s*Feaso') { $nhFeasoHits.Add("$addr ('$($txt.Substring(0, [math]::Min(55, $txt.Length)))')") }
          if ($txt -match '\bVBA\b|\.xlsm|macro') {
            if ($sname -ne "User Guide") { $vbaHits.Add("$addr ('$($txt.Substring(0, [math]::Min(55, $txt.Length)))')") }
          }
        }

        if ($null -eq $meta) { continue }

        if ($txt -ne "" -and $meta.FontName -ne "") {
          $fkey = "$($meta.FontName)"
          if (-not $fontCounts.ContainsKey($fkey)) { $fontCounts[$fkey] = 0 }
          $fontCounts[$fkey]++
        }

        # Check right:medium edge vs hidden col
        if ($meta.RightMed) {
          if ($ci -gt $maxRightMedCol -and $ci -le 60) { $maxRightMedCol = $ci }
          $nxtHid = ($colHidden.ContainsKey($ci + 1) -and $colHidden[$ci + 1])
          if ($nxtHid -and $ci -ge 6) {
            [void]$rightEdgeHidden.Add((Idx-ToCol $ci))
          }
          if ($mergedStarts.ContainsKey("$ci,$rn")) {
            $mergeBorderHits.Add($addr)
          }
          if (-not $mergedStarts.ContainsKey("$ci,$rn") -and -not $meta.Wrap -and $txt -ne "" -and $sname -ne "User Guide") {
            $w = if ($colWidth.ContainsKey($ci)) { $colWidth[$ci] } else { 9.0 }
            if ($txt.Length -gt ($w * 1.4 + 5) -and $txt -notmatch '^-?\d+(\.\d+)?$') {
              $spillHits.Add("$addr (len=$($txt.Length), w=$([math]::Round($w,1)))")
            }
          }
        }

        # Clipped wrapped text check
        if ($meta.Wrap -and $null -ne $rHt -and $txt -ne "" -and $txt -notmatch '^-?\d+(\.\d+)?$') {
          $w = if ($colWidth.ContainsKey($ci)) { $colWidth[$ci] } else { 9.0 }
          if ($mergedStarts.ContainsKey("$ci,$rn")) {
            $c2 = $mergedStarts["$ci,$rn"][0]
            $w = 0.0
            for ($k = $ci; $k -le $c2; $k++) {
              $w += if ($colWidth.ContainsKey($k)) { $colWidth[$k] } else { 9.0 }
            }
          }
          $explicitLines = ($txt -split "`n").Count
          $wrappedLines = 0
          foreach ($seg in ($txt -split "`n")) {
            $wrappedLines += [math]::Max(1, [math]::Ceiling($seg.Length / [math]::Max(1.0, $w * 1.25)))
          }
          $estLines = [math]::Max($explicitLines, $wrappedLines)
          if ($estLines -ge 2 -and $rHt -lt ($estLines * 9.5)) {
            $clipHits.Add("$addr (~$estLines lines, ht=$rHt, w=$([math]::Round($w,1)))")
          }
        }

        # Narrow column for header label (rows 1-12, bold non-merged)
        if ($rn -le 12 -and $meta.Bold -and -not $meta.Wrap -and -not $mergedStarts.ContainsKey("$ci,$rn") -and $txt -ne "" -and $txt.Length -le 28 -and $txt -notmatch '^-?\d') {
          $w = if ($colWidth.ContainsKey($ci)) { $colWidth[$ci] } else { 9.0 }
          if ($w -lt ($txt.Length * 0.85) -and $w -lt 18 -and $sname -notin @("User Guide","Chart","Gantt")) {
            $narrowHeaderHits.Add("$addr ('$txt', w=$([math]::Round($w,1)))")
          }
        }

        # Non-blank-zero currency format on Cashflow / Cost Report / Stage Summary numeric rows
        if ($sname -in @("Cashflow","Stage Summary","Cost Report") -and $rn -ge 10 -and $meta.NumFmtCode -match '\$' -and $meta.NumFmtCode -notmatch ';""|;""|;"-"|;-|;"') {
          if ($zeroCurrHits.Count -lt 5) {
            $zeroCurrHits.Add("$addr (fmt=$($meta.NumFmtCode))")
          }
        }
      }
    }

    if ($dupCount -gt 0) { Add-Finding $sname "ERROR" "$dupCount duplicate cell addresses" ; $structuralErrs++ }
    if ($oobStyles -gt 0) { Add-Finding $sname "ERROR" "$oobStyles cells reference out-of-bounds style index >= $xfCount" ; $structuralErrs++ }

    if ($isAuditTarget) {
      if ($nhFeasoHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Old 'NH Feaso' text ($($nhFeasoHits.Count)): $(($nhFeasoHits | Select-Object -First 4) -join ', ')"
      }
      if ($vbaHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Legacy VBA/macro text ($($vbaHits.Count)): $(($vbaHits | Select-Object -First 3) -join ', ')"
      }
      if ($rightEdgeHidden.Count -gt 0) {
        Add-Finding $sname "WARN" "right:medium border adjacent to hidden col(s): $(($rightEdgeHidden | Sort-Object) -join ', ')"
      }
      if ($clipHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Potentially clipped wrapped text ($($clipHits.Count)): $(($clipHits | Select-Object -First 5) -join '; ')"
      }
      if ($mergeBorderHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Merge start cell has right:medium border ($($mergeBorderHits.Count)): $(($mergeBorderHits | Select-Object -First 5) -join ', ')"
      }
      if ($spillHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Text may spill past right:medium ($($spillHits.Count)): $(($spillHits | Select-Object -First 5) -join '; ')"
      }
      if ($narrowHeaderHits.Count -gt 0) {
        Add-Finding $sname "WARN" "Possibly tight header column widths ($($narrowHeaderHits.Count)): $(($narrowHeaderHits | Select-Object -First 5) -join '; ')"
      }
      if ($fontCounts.Count -gt 1) {
        $fDesc = ($fontCounts.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', '
        Add-Finding $sname "INFO" "Mixed fonts: $fDesc"
      }
    }
  }

  if ($structuralErrs -eq 0) {
    $passes.Add("All $sheetCount sheets passed OOXML structure checks (order, protection, _xlfn, dups, style bounds)")
  }

  # 5. Web / Sidebar / Deploy checks
  if ($SiteDir -and (Test-Path $SiteDir)) {
    $siteFull = (Resolve-Path $SiteDir).Path
    foreach ($jf in @("app.js","settings.js","sw.js")) {
      $jp = Join-Path $siteFull $jf
      if (Test-Path $jp) {
        $bal = Check-JsBalance $jp
        if ($bal -eq "OK") { $passes.Add("JS balance OK: $jf") }
        else { $errors.Add("JS balance FAIL: $jf -> $bal") }
      }
    }

    # DOM ID parity
    $htmlIds = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($hf in @("index.html","settings.html")) {
      $hp = Join-Path $siteFull $hf
      if (Test-Path $hp) {
        $hTxt = [System.IO.File]::ReadAllText($hp)
        foreach ($m in [regex]::Matches($hTxt, '\bid="([^"]+)"')) { [void]$htmlIds.Add($m.Groups[1].Value) }
      }
    }
    $missingIds = New-Object System.Collections.Generic.List[string]
    foreach ($jf in @("app.js","settings.js")) {
      $jp = Join-Path $siteFull $jf
      if (Test-Path $jp) {
        $jTxt = [System.IO.File]::ReadAllText($jp)
        foreach ($m in [regex]::Matches($jTxt, '\$\("([^"]+)"\)')) {
          $id = $m.Groups[1].Value
          if (-not $htmlIds.Contains($id)) {
            if (-not $missingIds.Contains("${jf}:$id")) { $missingIds.Add("${jf}:$id") }
          }
        }
      }
    }
    if ($missingIds.Count -eq 0) { $passes.Add("DOM ID parity OK (0 missing IDs)") }
    else { $errors.Add("Missing DOM IDs: $($missingIds -join ', ')") }

    # Pure ASCII checks on deploy/* and build_v*.ps1 / tools/*.ps1
    $asciiTargets = @()
    $deployDir = Join-Path $siteFull "deploy"
    if (Test-Path $deployDir) {
      $asciiTargets += Get-ChildItem $deployDir -File | Where-Object { $_.Extension -in ".xml",".ps1" }
    }
    $toolsDir = Join-Path $siteFull "tools"
    if (Test-Path $toolsDir) {
      $asciiTargets += Get-ChildItem $toolsDir -File -Filter "*.ps1"
    }
    $asciiBad = 0
    foreach ($af in $asciiTargets) {
      $bytes = [System.IO.File]::ReadAllBytes($af.FullName)
      foreach ($b in $bytes) {
        if ($b -gt 127) {
          $errors.Add("Non-ASCII byte ($b) in $($af.FullName)")
          $asciiBad++
          break
        }
      }
    }
    if ($asciiBad -eq 0) { $passes.Add("Pure ASCII OK ($($asciiTargets.Count) deploy/tool files)") }

    # Version parity check
    $vjPath = Join-Path $siteFull "version.json"
    if (Test-Path $vjPath) {
      $vj = Get-Content $vjPath -Raw | ConvertFrom-Json
      $ver = $vj.version
      $tpl = $vj.template
      $passes.Add("version.json -> sidebar=$ver, template=$tpl")
      $appTxt = [System.IO.File]::ReadAllText((Join-Path $siteFull "app.js"))
      if ($appTxt -notmatch "SIDEBAR_VERSION\s*=\s*""$([regex]::Escape($ver))""") {
        $errors.Add("app.js SIDEBAR_VERSION does not match version.json ($ver)")
      }
      if ($appTxt -match '(v1Tag|pV1Tag|v1DealTag)\s*===\s*"v3\d"') {
        $errors.Add("app.js contains hardcoded template-version equality check (use parseTemplateVersion() >= N)")
      } else {
        $passes.Add("app.js uses numeric template version detection (no hardcoded === 'v3x')")
      }
      foreach ($vf in @("index.html","settings.html","sw.js")) {
        $vTxt = [System.IO.File]::ReadAllText((Join-Path $siteFull $vf))
        if ($vTxt -notmatch [regex]::Escape("v=$ver") -and $vTxt -notmatch [regex]::Escape("v$ver")) {
          $errors.Add("$vf does not reference version $ver")
        }
      }
    }
  }
} finally {
  $zip.Dispose()
  $fs.Dispose()
}

# Build Markdown report
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# OOXML & Visual Linter Report")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("- **Workbook:** ``$fullXlsx``")
[void]$sb.AppendLine("- **Summary:** PASSED: $($passes.Count) | ERRORS: $($errors.Count) | WARNINGS: $($warnings.Count)")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("## Passing Checks")
foreach ($p in $passes) { [void]$sb.AppendLine("- [PASS] $p") }
if ($errors.Count -gt 0) {
  [void]$sb.AppendLine("")
  [void]$sb.AppendLine("## Errors (Must Fix)")
  foreach ($e in $errors) { [void]$sb.AppendLine("- [ERROR] $e") }
}
[void]$sb.AppendLine("")
[void]$sb.AppendLine("## Findings by Sheet (Visible + Live)")
foreach ($sn in ($findingsBySheet.Keys | Sort-Object)) {
  [void]$sb.AppendLine("### $sn")
  foreach ($f in $findingsBySheet[$sn]) { [void]$sb.AppendLine("- $f") }
}

$report = $sb.ToString()
if ($OutReportPath) {
  $parentDir = Split-Path -Parent $OutReportPath
  if ($parentDir -and -not (Test-Path $parentDir)) { New-Item -ItemType Directory -Path $parentDir -Force | Out-Null }
  [System.IO.File]::WriteAllText($OutReportPath, $report)
}
Write-Output $report
if ($errors.Count -gt 0) { exit 1 } else { exit 0 }
