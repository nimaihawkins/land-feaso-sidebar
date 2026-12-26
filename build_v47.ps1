# ==============================================================================
# build_v47.ps1 - Surgical OOXML Patch: AU_Land_Feaso_Template_v46 -> v47
# Pure ASCII script. Zero openpyxl writes.
#
# Changes in v47:
#   1. Calc (sheet20.xml): Unscheduled cost timing gate on all explicit manual-
#      timing cost rows (PROF, CIVIL, STAT, MKT, HOLD, BOND, A3..A20, P1..P8
#      Acq rows, CUST1..CUST3). Leaves Contingency, Commissions, Auto Land
#      Tax/Council Rates, and Stamp Duty untouched.
#      - Non-HOLD: F = IFERROR(MAX(0,N(Costs!I{r})),0)
#                  G = IF(F{cr}>0,IFERROR(MAX(0,N(Costs!J{r})),0),0)
#      - HOLD:     F = IFERROR(MAX(0,N(Costs!I{r})),0)
#                  G = IF(F{cr}>0,IF(LEFT($H{cr},1)="D",MAX(1,Rev_EndM-F{cr}+1),IFERROR(MAX(0,N(Costs!J{r})),0)),0)
#                  Plus gates LEFT($H{cr},1)="D" in K..IP shared masters on
#                  AND(LEFT($H{cr},1)="D",$F{cr}>0,{col}$3>=$F{cr}).
#      - Adds Calc!H1154 helper counting priced unscheduled rows (E<>0, G=0).
#   2. styles.xml: Appends 1 dxf (soft red fill #FEE2E2 + dark red font #991B1B).
#   3. Costs (sheet4.xml):
#      - Bumps Costs!V1 -> v47
#      - Wraps Cashflow Period col N with IF(OR(N(I)<=0,N(J)<=0),"Unscheduled",...)
#        (HOLD allows K="DS" when N(I)>0). Preserves shared masters for
#        Stamp Duty (128:129), Commissions (1180:1181), Auto Hold (1216:1219).
#      - Adds highest-priority red Conditional Formatting rules (stopIfTrue="1")
#        on Start (I) and Span (J) whenever $H<>0 and Start/Span missing or <=0.
#      - Enforces strict OOXML CT_Worksheet child element order.
# ==============================================================================
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$RepoRoot = $PSScriptRoot
$SrcPath = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v46.xlsx"
$DstPath = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v47.xlsx"

if (-not (Test-Path $SrcPath)) { throw "Missing source template: $SrcPath" }

$MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

function Read-ZipText([System.IO.Compression.ZipArchive]$zip, [string]$entryName) {
    $e = $zip.GetEntry($entryName)
    if ($null -eq $e) { throw "ZIP entry not found: $entryName" }
    $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Write-ZipText([System.IO.Compression.ZipArchive]$zip, [string]$entryName, [string]$text) {
    $e = $zip.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $sw = New-Object System.IO.StreamWriter($e.Open(), $utf8NoBom)
    try { $sw.Write($text) } finally { $sw.Close() }
}

function Xml-Esc([string]$s) {
    return $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;")
}

function Xml-Unesc([string]$s) {
    return $s.Replace("&quot;", '"').Replace("&gt;", ">").Replace("&lt;", "<").Replace("&amp;", "&")
}

function Get-XmlString([System.Xml.XmlDocument]$doc) {
    $sw = New-Object System.IO.StringWriter
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.OmitXmlDeclaration = $false
    $settings.Indent = $false
    $sb = New-Object System.Text.StringBuilder
    $xw = [System.Xml.XmlWriter]::Create($sb, $settings)
    $doc.Save($xw)
    $xw.Flush()
    $xw.Close()
    $out = $sb.ToString()
    # Replace UTF-16 declaration written by StringBuilder writer with UTF-8
    $out = [regex]::Replace($out, '^<\?xml version="1\.0" encoding="utf-16"([^?]*)\?>', '<?xml version="1.0" encoding="UTF-8"$1?>')
    return $out
}

function Sort-WorksheetChildren([System.Xml.XmlDocument]$doc) {
    $order = @(
        "sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData",
        "sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter",
        "sortState","dataConsolidate","customSheetViews","mergeCells","phoneticPr",
        "conditionalFormatting","dataValidations","hyperlinks","printOptions",
        "pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks",
        "customProperties","cellWatches","ignoredErrors","smartTags","drawing",
        "legacyDrawing","legacyDrawingHF","picture","oleObjects","controls",
        "webPublishItems","tableParts","extLst"
    )
    $rank = @{}
    for ($i = 0; $i -lt $order.Count; $i++) { $rank[$order[$i]] = $i }

    $ws = $doc.DocumentElement
    $nodes = @()
    foreach ($ch in $ws.ChildNodes) {
        if ($ch.NodeType -eq [System.Xml.XmlNodeType]::Element) {
            $r = if ($rank.ContainsKey($ch.LocalName)) { $rank[$ch.LocalName] } else { 999 }
            $nodes += [PSCustomObject]@{ Rank = $r; Orig = $nodes.Count; Node = $ch }
        }
    }
    $sorted = $nodes | Sort-Object Rank, Orig
    foreach ($item in $sorted) {
        [void]$ws.AppendChild($item.Node)
    }
}

Write-Host "Reading $SrcPath (FileShare.ReadWrite)..."
$srcStream = [System.IO.File]::Open($SrcPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$srcZip = New-Object System.IO.Compression.ZipArchive($srcStream, [System.IO.Compression.ZipArchiveMode]::Read)

$tmpDst = $DstPath + ".tmp"
if (Test-Path $tmpDst) { Remove-Item -Force $tmpDst }
$dstStream = [System.IO.File]::Open($tmpDst, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
$dstZip = New-Object System.IO.Compression.ZipArchive($dstStream, [System.IO.Compression.ZipArchiveMode]::Create)

$patchedCount = 0

try {
    # Locate sheet paths dynamically from workbook.xml + rels
    $wbXml = [xml](Read-ZipText $srcZip "xl/workbook.xml")
    $relsXml = [xml](Read-ZipText $srcZip "xl/_rels/workbook.xml.rels")
    $relMap = @{}
    foreach ($r in $relsXml.Relationships.Relationship) {
        $relMap[$r.Id] = $r.Target.TrimStart("/")
    }
    $sheetPathMap = @{}
    foreach ($sh in $wbXml.workbook.sheets.sheet) {
        $rid = $sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        $tgt = $relMap[$rid]
        if (-not $tgt.StartsWith("xl/")) { $tgt = "xl/" + $tgt }
        $sheetPathMap[$sh.name] = $tgt
    }
    $costsEntry = $sheetPathMap["Costs"]
    $calcEntry = $sheetPathMap["Calc"]
    Write-Host "Resolved Costs=$costsEntry | Calc=$calcEntry"

    # 1. Read & patch styles.xml (append 1 red warning dxf)
    $stylesRaw = Read-ZipText $srcZip "xl/styles.xml"
    $stylesDoc = New-Object System.Xml.XmlDocument
    $stylesDoc.PreserveWhitespace = $true
    $stylesDoc.LoadXml($stylesRaw)
    $nsMgrSt = New-Object System.Xml.XmlNamespaceManager($stylesDoc.NameTable)
    $nsMgrSt.AddNamespace("m", $MainNs)
    $dxfsNode = $stylesDoc.SelectSingleNode("/m:styleSheet/m:dxfs", $nsMgrSt)
    if ($null -eq $dxfsNode) { throw "No <dxfs> node found in styles.xml" }
    $redDxfId = $dxfsNode.ChildNodes.Count

    $dxfEl = $stylesDoc.CreateElement("dxf", $MainNs)
    $fontEl = $stylesDoc.CreateElement("font", $MainNs)
    $fcEl = $stylesDoc.CreateElement("color", $MainNs)
    $fcEl.SetAttribute("rgb", "FF991B1B")
    [void]$fontEl.AppendChild($fcEl)
    [void]$dxfEl.AppendChild($fontEl)

    $fillEl = $stylesDoc.CreateElement("fill", $MainNs)
    $pfEl = $stylesDoc.CreateElement("patternFill", $MainNs)
    $pfEl.SetAttribute("patternType", "solid")
    $fgEl = $stylesDoc.CreateElement("fgColor", $MainNs)
    $fgEl.SetAttribute("rgb", "FFFEE2E2")
    $bgEl = $stylesDoc.CreateElement("bgColor", $MainNs)
    $bgEl.SetAttribute("rgb", "FFFEE2E2")
    [void]$pfEl.AppendChild($fgEl)
    [void]$pfEl.AppendChild($bgEl)
    [void]$fillEl.AppendChild($pfEl)
    [void]$dxfEl.AppendChild($fillEl)

    [void]$dxfsNode.AppendChild($dxfEl)
    $dxfsNode.SetAttribute("count", [string]$dxfsNode.ChildNodes.Count)
    $newStylesText = Get-XmlString $stylesDoc
    Write-Host "Appended red unscheduled dxf id=$redDxfId (dxfs count=$($dxfsNode.ChildNodes.Count))."

    # 2. Read & patch Calc (sheet20.xml) via fast compiled regex (keeps 50MB XML super quick!)
    $calcRaw = Read-ZipText $srcZip $calcEntry

    # Build lookup of target Calc rows -> Costs row
    $calcStdMap = @{}
    for ($i = 0; $i -lt 300; $i++) { $calcStdMap[(132 + $i)] = (260 + $i) }   # PROF
    for ($i = 0; $i -lt 300; $i++) { $calcStdMap[(432 + $i)] = (567 + $i) }   # CIVIL
    for ($i = 0; $i -lt 300; $i++) { $calcStdMap[(732 + $i)] = (874 + $i) }   # STAT
    for ($i = 0; $i -lt 28;  $i++) { $calcStdMap[(1034 + $i)] = (1182 + $i) } # MKT
    for ($i = 0; $i -lt 300; $i++) { $calcStdMap[(1315 + $i)] = (1254 + $i) } # BOND
    for ($i = 0; $i -lt 18;  $i++) { $calcStdMap[(1620 + $i)] = (130 + $i) }  # A3..A20 Simple Acq
    for ($p = 0; $p -lt 8;   $p++) {                                          # P1..P8 Acq3..Acq8
        for ($k = 0; $k -lt 6; $k++) {
            $calcStdMap[(1877 + $p * 6 + $k)] = (154 + $p * 12 + $k)
        }
    }
    for ($i = 0; $i -lt 60;  $i++) { $calcStdMap[(1930 + $i)] = (1578 + $i) } # CUST1
    for ($i = 0; $i -lt 60;  $i++) { $calcStdMap[(1990 + $i)] = (1644 + $i) } # CUST2
    for ($i = 0; $i -lt 60;  $i++) { $calcStdMap[(2050 + $i)] = (1710 + $i) } # CUST3

    $calcHoldMap = @{}
    for ($i = 0; $i -lt 26; $i++) { $calcHoldMap[(1066 + $i)] = (1220 + $i) } # HOLD

    $unschedCountFormula = 'COUNTIFS(E132:E1031,"&lt;&gt;0",G132:G1031,0)+COUNTIFS(E1034:E1061,"&lt;&gt;0",G1034:G1061,0)+COUNTIFS(E1066:E1091,"&lt;&gt;0",G1066:G1091,0)+COUNTIFS(E1315:E1614,"&lt;&gt;0",G1315:G1614,0)+COUNTIFS(E1620:E1637,"&lt;&gt;0",G1620:G1637,0)+COUNTIFS(E1877:E1924,"&lt;&gt;0",G1877:G1924,0)+COUNTIFS(E1930:E2109,"&lt;&gt;0",G1930:G2109,0)'

    $calcPatchedRows = 0
    $holdKPatched = 0
    $calcH1154Done = $false

    $rxRow = New-Object System.Text.RegularExpressions.Regex('<row r="(\d+)"([^>]*)>(.*?)</row>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $rxCellF = New-Object System.Text.RegularExpressions.Regex('<c r="F(\d+)"([^>]*)>.*?</c>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $rxCellG = New-Object System.Text.RegularExpressions.Regex('<c r="G(\d+)"([^>]*)>.*?</c>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $rxHoldDS = New-Object System.Text.RegularExpressions.Regex('(<c r="([A-Z]+)(106[6-9]|107\d|108\d|109[01])"[^>]*><f t="shared"[^>]*>)IF\(LEFT\(\$H\3,1\)="D",', [System.Text.RegularExpressions.RegexOptions]::None)

    $newCalcText = $rxRow.Replace($calcRaw, {
        param($m)
        $cr = [int]$m.Groups[1].Value
        $attrs = $m.Groups[2].Value
        $body = $m.Groups[3].Value

        if ($cr -eq 1154) {
            # Insert H1154 right before I1154
            if ($body -notmatch '<c r="H1154"') {
                $hCell = '<c r="H1154"><f>' + $unschedCountFormula + '</f><v>0</v></c>'
                $idxI = $body.IndexOf('<c r="I1154"')
                if ($idxI -ge 0) {
                    $body = $body.Substring(0, $idxI) + $hCell + $body.Substring($idxI)
                    $script:calcH1154Done = $true
                }
            }
            return '<row r="' + $cr + '"' + $attrs + '>' + $body + '</row>'
        }

        if ($calcStdMap.ContainsKey($cr)) {
            $costsR = $calcStdMap[$cr]
            $newF = 'IFERROR(MAX(0,N(Costs!I' + $costsR + ')),0)'
            $newG = 'IF(F' + $cr + '&gt;0,IFERROR(MAX(0,N(Costs!J' + $costsR + ')),0),0)'
            $body = $rxCellF.Replace($body, { param($cf) '<c r="F' + $cr + '"' + $cf.Groups[2].Value + '><f>' + $newF + '</f><v>0</v></c>' }, 1)
            $body = $rxCellG.Replace($body, { param($cg) '<c r="G' + $cr + '"' + $cg.Groups[2].Value + '><f>' + $newG + '</f><v>0</v></c>' }, 1)
            $script:calcPatchedRows++
            return '<row r="' + $cr + '"' + $attrs + '>' + $body + '</row>'
        }

        if ($calcHoldMap.ContainsKey($cr)) {
            $costsR = $calcHoldMap[$cr]
            $newF = 'IFERROR(MAX(0,N(Costs!I' + $costsR + ')),0)'
            $newG = 'IF(F' + $cr + '&gt;0,IF(LEFT($H' + $cr + ',1)="D",MAX(1,Rev_EndM-F' + $cr + '+1),IFERROR(MAX(0,N(Costs!J' + $costsR + ')),0)),0)'
            $body = $rxCellF.Replace($body, { param($cf) '<c r="F' + $cr + '"' + $cf.Groups[2].Value + '><f>' + $newF + '</f><v>0</v></c>' }, 1)
            $body = $rxCellG.Replace($body, { param($cg) '<c r="G' + $cr + '"' + $cg.Groups[2].Value + '><f>' + $newG + '</f><v>0</v></c>' }, 1)
            $body2 = $rxHoldDS.Replace($body, {
                param($hm)
                $col = $hm.Groups[2].Value
                $script:holdKPatched++
                return $hm.Groups[1].Value + 'IF(AND(LEFT($H' + $cr + ',1)="D",$F' + $cr + '&gt;0,' + $col + '$3&gt;=$F' + $cr + '),'
            })
            $script:calcPatchedRows++
            return '<row r="' + $cr + '"' + $attrs + '>' + $body2 + '</row>'
        }

        return $m.Value
    })

    if (-not $calcH1154Done) { throw "Failed to insert Calc!H1154" }
    Write-Host "Patched Calc: $calcPatchedRows cost rows gated, $holdKPatched HOLD DS shared masters gated, Calc!H1154 inserted."

    # 3. Read & patch Costs (sheet4.xml) via XmlDocument
    $costsRaw = Read-ZipText $srcZip $costsEntry
    $costsDoc = New-Object System.Xml.XmlDocument
    $costsDoc.PreserveWhitespace = $true
    $costsDoc.LoadXml($costsRaw)
    $nsMgrC = New-Object System.Xml.XmlNamespaceManager($costsDoc.NameTable)
    $nsMgrC.AddNamespace("m", $MainNs)

    # 3a. Bump Costs!V1 -> v47
    $v1Node = $costsDoc.SelectSingleNode("//m:sheetData/m:row[@r='1']/m:c[@r='V1']", $nsMgrC)
    if ($null -eq $v1Node) { throw "Costs!V1 not found" }
    $v1Node.SetAttribute("t", "inlineStr")
    $v1Node.InnerXml = '<is xmlns="' + $MainNs + '"><t>v47</t></is>'

    # 3b. Update Costs!N formulas on target explicit cost blocks (preserve 128:129, 1180:1181, 1216:1219, 253!)
    function Make-StdPeriodFormula([int]$r) {
        return 'IF(OR(T' + $r + '<0,H' + $r + '=0),"",IF(OR(N(I' + $r + ')<=0,N(J' + $r + ')<=0),"Unscheduled",TEXT(EDATE(In_Start,N(I' + $r + ')-1),"mmm-yy")&IF(N(J' + $r + ')>1," - "&TEXT(EDATE(In_Start,N(I' + $r + ')+N(J' + $r + ')-2),"mmm-yy"),"")))'
    }
    function Make-HoldPeriodFormula([int]$r) {
        return 'IF(OR(T' + $r + '<0,H' + $r + '=0),"",IF(OR(N(I' + $r + ')<=0,AND(K' + $r + '<>"DS",N(J' + $r + ')<=0)),"Unscheduled",IF(K' + $r + '="DS",TEXT(EDATE(In_Start,N(I' + $r + ')-1),"mmm-yy")&" - "&TEXT(EDATE(In_Start,MAX(N(I' + $r + '),Rev_EndM)-1),"mmm-yy")&" (DS)",TEXT(EDATE(In_Start,N(I' + $r + ')-1),"mmm-yy")&IF(N(J' + $r + ')>1," - "&TEXT(EDATE(In_Start,N(I' + $r + ')+N(J' + $r + ')-2),"mmm-yy"),""))))'
    }
    function Make-BondPeriodFormula([int]$r) {
        return 'IF(OR(T' + $r + '<0,H' + $r + '=0),"",IF(OR(N(I' + $r + ')<=0,N(J' + $r + ')<=0),"Unscheduled",TEXT(EDATE(In_Start,N(I' + $r + ')-1),"mmm-yy")&" -> "&TEXT(EDATE(In_Start,N(I' + $r + ')+N(J' + $r + ')-1),"mmm-yy")))'
    }

    # First, truncate the 3 shared formula masters whose ranges overlap auto rows so Excel never repairs them:
    # si=6 (N128:N147 -> N128:N129), si=141 (N1180:N1209 -> N1180:N1181), si=148 (N1216:N1245 -> N1216:N1219)
    $truncMap = @{
        "N128"  = "N128:N129"
        "N1180" = "N1180:N1181"
        "N1216" = "N1216:N1219"
    }
    foreach ($addr in $truncMap.Keys) {
        $fNode = $costsDoc.SelectSingleNode("//m:sheetData/m:row/m:c[@r='" + $addr + "']/m:f", $nsMgrC)
        if ($null -ne $fNode -and $fNode.GetAttribute("t") -eq "shared") {
            $fNode.SetAttribute("ref", $truncMap[$addr])
        }
    }

    # Build exact list of rows to update in Costs!N
    $targetNRows = New-Object System.Collections.Generic.List[int]
    $rowKind = @{}
    foreach ($r in (130..147))   { $targetNRows.Add($r); $rowKind[$r] = "std" }
    for ($p = 0; $p -lt 8; $p++) {
        for ($k = 0; $k -lt 6; $k++) {
            $rn = 154 + $p * 12 + $k
            $targetNRows.Add($rn); $rowKind[$rn] = "std"
        }
    }
    foreach ($r in (260..559))   { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (567..866))   { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (874..1173))  { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (1182..1209)) { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (1220..1245)) { $targetNRows.Add($r); $rowKind[$r] = "hold" }
    foreach ($r in (1254..1553)) { $targetNRows.Add($r); $rowKind[$r] = "bond" }
    foreach ($r in (1578..1637)) { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (1644..1703)) { $targetNRows.Add($r); $rowKind[$r] = "std" }
    foreach ($r in (1710..1769)) { $targetNRows.Add($r); $rowKind[$r] = "std" }

    # Index target N cells in one pass
    $nUpdated = 0
    $rowNodeMap = @{}
    foreach ($rowNode in $costsDoc.SelectNodes("//m:sheetData/m:row", $nsMgrC)) {
        $rn = [int]$rowNode.GetAttribute("r")
        if ($rowKind.ContainsKey($rn)) { $rowNodeMap[$rn] = $rowNode }
    }

    foreach ($rn in $targetNRows) {
        if (-not $rowNodeMap.ContainsKey($rn)) { continue }
        $rowNode = $rowNodeMap[$rn]
        $cNode = $rowNode.SelectSingleNode("m:c[@r='N" + $rn + "']", $nsMgrC)
        if ($null -eq $cNode) { continue }
        $fText = switch ($rowKind[$rn]) {
            "hold" { Make-HoldPeriodFormula $rn }
            "bond" { Make-BondPeriodFormula $rn }
            default { Make-StdPeriodFormula $rn }
        }
        $cNode.SetAttribute("t", "str")
        # Remove existing children (shared f / old v) cleanly and write plain formula
        $cNode.InnerXml = ""
        $fEl = $costsDoc.CreateElement("f", $MainNs)
        $fEl.InnerText = $fText
        [void]$cNode.AppendChild($fEl)
        $nUpdated++
    }
    Write-Host "Updated $nUpdated Costs!N (Cashflow period) cells with Unscheduled guard."

    # 3c. Add high-priority red Conditional Formatting rules (stopIfTrue="1") on I and J cols
    $existingCfs = @($costsDoc.SelectNodes("/m:worksheet/m:conditionalFormatting", $nsMgrC))
    $newRules = @()
    function Add-CfRule([string]$sqref, [string]$formula) {
        $script:newRules += [PSCustomObject]@{ Sqref = $sqref; Formula = $formula }
    }

    # Standard blocks: Start (I) and Span (J)
    $stdBlocks = @(
        @(130, 147),
        @(260, 559),
        @(567, 866),
        @(874, 1173),
        @(1182, 1209),
        @(1254, 1553),
        @(1578, 1637),
        @(1644, 1703),
        @(1710, 1769)
    )
    for ($p = 0; $p -lt 8; $p++) {
        $stdBlocks += ,@( (154 + $p * 12), (159 + $p * 12) )
    }
    foreach ($blk in $stdBlocks) {
        $s = $blk[0]; $e = $blk[1]
        Add-CfRule ("I" + $s + ":I" + $e) ("AND(`$H" + $s + "<>0,N(I" + $s + ")<=0)")
        Add-CfRule ("J" + $s + ":J" + $e) ("AND(`$H" + $s + "<>0,N(J" + $s + ")<=0)")
    }
    # HOLD block: Span optional when Spread="DS"
    Add-CfRule "I1220:I1245" 'AND($H1220<>0,N(I1220)<=0)'
    Add-CfRule "J1220:J1245" 'AND($H1220<>0,$K1220<>"DS",N(J1220)<=0)'

    $prioOffset = $newRules.Count
    # Bump existing CF priorities so new red warning rules always win
    foreach ($cf in $existingCfs) {
        foreach ($rule in $cf.SelectNodes("m:cfRule", $nsMgrC)) {
            $oldP = [int]$rule.GetAttribute("priority")
            $rule.SetAttribute("priority", [string]($oldP + $prioOffset))
        }
    }

    $wsEl = $costsDoc.DocumentElement
    $prio = 1
    $insertRef = if ($existingCfs.Count -gt 0) { $existingCfs[0] } else { $null }
    foreach ($nr in $newRules) {
        $cfEl = $costsDoc.CreateElement("conditionalFormatting", $MainNs)
        $cfEl.SetAttribute("sqref", $nr.Sqref)
        $rEl = $costsDoc.CreateElement("cfRule", $MainNs)
        $rEl.SetAttribute("type", "expression")
        $rEl.SetAttribute("dxfId", [string]$redDxfId)
        $rEl.SetAttribute("priority", [string]$prio)
        $rEl.SetAttribute("stopIfTrue", "1")
        $fmEl = $costsDoc.CreateElement("formula", $MainNs)
        $fmEl.InnerText = $nr.Formula
        [void]$rEl.AppendChild($fmEl)
        [void]$cfEl.AppendChild($rEl)
        if ($null -ne $insertRef) {
            [void]$wsEl.InsertBefore($cfEl, $insertRef)
        } else {
            [void]$wsEl.AppendChild($cfEl)
        }
        $prio++
    }

    Sort-WorksheetChildren $costsDoc
    $newCostsText = Get-XmlString $costsDoc
    Write-Host "Added $($newRules.Count) red unscheduled CF rules on Costs (dxfId=$redDxfId, priorities 1..$($newRules.Count))."

    # 4. Write new ZIP copying all untouched parts byte-for-byte
    foreach ($entry in $srcZip.Entries) {
        $name = $entry.FullName
        if ($name -eq "xl/styles.xml") {
            Write-ZipText $dstZip $name $newStylesText
            $patchedCount++
        } elseif ($name -eq $calcEntry) {
            Write-ZipText $dstZip $name $newCalcText
            $patchedCount++
        } elseif ($name -eq $costsEntry) {
            Write-ZipText $dstZip $name $newCostsText
            $patchedCount++
        } else {
            $dstEntry = $dstZip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
            $inS = $entry.Open()
            $outS = $dstEntry.Open()
            $inS.CopyTo($outS)
            $inS.Close()
            $outS.Close()
        }
    }
} finally {
    $dstZip.Dispose()
    $dstStream.Dispose()
    $srcZip.Dispose()
    $srcStream.Dispose()
}

if (Test-Path $DstPath) { Remove-Item -Force $DstPath }
Move-Item -Force $tmpDst $DstPath

$v46Len = (Get-Item $SrcPath).Length
$v47Len = (Get-Item $DstPath).Length
$delta = $v47Len - $v46Len
Write-Host "Built $DstPath ($v47Len bytes vs v46 $v46Len bytes, delta=$delta bytes, patched $patchedCount XML parts)"
