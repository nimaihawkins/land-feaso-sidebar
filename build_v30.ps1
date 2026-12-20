# Build AU_Land_Feaso_Template_v30.xlsx from AU_Land_Feaso_Template_v29.xlsx (25 sheets).
# Surgical OOXML ZIP patcher (NEVER uses openpyxl; preserves charts/drawings/shared formulas).
#
# Enhancements:
#   1. Guards blank/empty stage lot counts against #VALUE! errors:
#        - Setup!M22:M71 (Stg_NDA): (N(L{r})/SUM($L$22:$L$71))*In_NDA
#        - Costs!H (all cost blocks): N(INDEX(Rev_StgLots,T{r})), N(Rev_TotLots), N(F{r})
#        - Stage Summary!E6:E17: N(Revenue!G{j})
#        - Calc!F/G (cost & revenue timing): IFERROR(MAX(1,N(...)),1)
#   2. Expands Lots tab capacity from 1,500 rows (10:1509) to 5,000 rows (10:5009):
#        - Defined names Lot_Area, Lot_Block, Lot_Net, Lot_Stage, Lot_Sub -> $5009
#        - Lots dimension A1:K5010, Row 5 summary formulas -> 5009, DataValidations -> 5009
#        - Row 1509 borders converted to interior styles; rows 1510..5009 added with
#          64-row shared formulas (G & I) starting at si=48; row 5009 gets bottom border;
#          trailing empty row 5010 added.
#   3. Sets hidden marker Costs!V1 = "v30" for instant template detection in Sidebar v0.14.

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v29.xlsx"
$DstXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v30.xlsx"

if (-not (Test-Path $SrcXlsx)) {
    throw "Missing source template: $SrcXlsx"
}

$NsM = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NsR = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$WsOrder = @(
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects",
    "controls", "webPublishItems", "tableParts", "extLst"
)
$WsRank = @{}
for ($i = 0; $i -lt $WsOrder.Count; $i++) { $WsRank[$WsOrder[$i]] = $i }

function Read-ZipText([System.IO.Compression.ZipArchive]$zip, [string]$entryPath) {
    $entry = $zip.GetEntry($entryPath)
    if ($null -eq $entry) { throw "ZIP entry not found: $entryPath" }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function To-XmlBytes([System.Xml.Linq.XDocument]$doc) {
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = $Utf8NoBom
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false
    $ms = New-Object System.IO.MemoryStream
    $xw = [System.Xml.XmlWriter]::Create($ms, $settings)
    $doc.Declaration = New-Object System.Xml.Linq.XDeclaration("1.0", "UTF-8", "yes")
    $doc.Save($xw)
    $xw.Flush()
    $xw.Close()
    return $ms.ToArray()
}

function Sort-WorksheetChildren([System.Xml.Linq.XElement]$wsRoot) {
    $children = @($wsRoot.Elements())
    $sorted = $true
    $prev = -1
    foreach ($ch in $children) {
        $nm = $ch.Name.LocalName
        $rk = if ($WsRank.ContainsKey($nm)) { $WsRank[$nm] } else { 999 }
        if ($rk -lt $prev) { $sorted = $false; break }
        $prev = $rk
    }
    if ($sorted) { return }
    $ordered = $children | Sort-Object {
        $nm = $_.Name.LocalName
        if ($WsRank.ContainsKey($nm)) { $WsRank[$nm] } else { 999 }
    }
    $wsRoot.RemoveNodes()
    foreach ($el in $ordered) { $wsRoot.Add($el) }
}

function Assert-XmlWellFormed([byte[]]$bytes, [string]$label) {
    $ms = New-Object System.IO.MemoryStream(,$bytes)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $xr = [System.Xml.XmlReader]::Create($ms, $settings)
    try {
        while ($xr.Read()) { }
    } catch {
        throw "XML well-formedness error in ${label}: $($_.Exception.Message)"
    } finally {
        $xr.Close()
        $ms.Close()
    }
}

Write-Host "Opening source template: $SrcXlsx"
$fsIn = [System.IO.File]::Open($SrcXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zin = New-Object System.IO.Compression.ZipArchive($fsIn, [System.IO.Compression.ZipArchiveMode]::Read)

try {
    $wbDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/workbook.xml"))
    $relsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/_rels/workbook.xml.rels"))
    $sstDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/sharedStrings.xml"))

    $relMap = @{}
    foreach ($rel in $relsDoc.Root.Elements()) {
        $relMap[$rel.Attribute("Id").Value] = $rel.Attribute("Target").Value.TrimStart("/")
    }
    $sheetPaths = @{}
    foreach ($sh in $wbDoc.Descendants($NsM + "sheet")) {
        $sheetPaths[$sh.Attribute("name").Value] = "xl/" + $relMap[$sh.Attribute($NsR + "id").Value]
    }
    foreach ($req in @("Setup", "Costs", "Lots", "Stage Summary", "Calc")) {
        if (-not $sheetPaths.ContainsKey($req)) { throw "Required sheet missing: $req" }
    }

    # 1. Update workbook.xml defined names for Lots (1509 -> 5009)
    $lotNamesUpdated = 0
    $targetNames = @("Lot_Area", "Lot_Block", "Lot_Net", "Lot_Stage", "Lot_Sub")
    foreach ($dn in $wbDoc.Descendants($NsM + "definedName")) {
        $nm = $dn.Attribute("name").Value
        if ($targetNames -contains $nm) {
            if ($dn.Value -match '\$1509$') {
                $dn.Value = $dn.Value -replace '\$1509$', '$5009'
                $lotNamesUpdated++
            }
        }
    }
    if ($lotNamesUpdated -ne 5) {
        throw "Expected to update 5 Lot_* defined names, updated $lotNamesUpdated"
    }
    Write-Host "  [1/6] workbook.xml: updated $lotNamesUpdated Lot_* defined names to `$5009"

    # 2. Add "v30" to sharedStrings.xml
    $siList = @($sstDoc.Root.Elements($NsM + "si"))
    $v30Idx = -1
    for ($i = 0; $i -lt $siList.Count; $i++) {
        $children = @($siList[$i].Elements())
        if ($children.Count -eq 1 -and $children[0].Name -eq ($NsM + "t") -and $children[0].Value -eq "v30") {
            $v30Idx = $i
            break
        }
    }
    if ($v30Idx -lt 0) {
        $tEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("t"), "v30")
        $newSi = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("si"), $tEl)
        $sstDoc.Root.Add($newSi)
        $v30Idx = $siList.Count
        $oldCnt = [int]$sstDoc.Root.Attribute("count").Value
        $sstDoc.Root.SetAttributeValue("count", [string]($oldCnt + 1))
        $sstDoc.Root.SetAttributeValue("uniqueCount", [string]($siList.Count + 1))
    }
    Write-Host "  [2/6] sharedStrings.xml: 'v30' index = $v30Idx (uniqueCount=$($sstDoc.Root.Attribute('uniqueCount').Value))"

    # 3. Patch Setup!M22:M71 (Stg_NDA)
    $setupDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Setup"]))
    $setupPatched = 0
    foreach ($row in $setupDoc.Root.Element($NsM + "sheetData").Elements($NsM + "row")) {
        $rn = [int]$row.Attribute("r").Value
        if ($rn -lt 22 -or $rn -gt 71) { continue }
        foreach ($c in $row.Elements($NsM + "c")) {
            if ($c.Attribute("r").Value -eq "M$rn") {
                $fEl = $c.Element($NsM + "f")
                if ($null -ne $fEl) {
                    $pat = "\(L$rn/SUM\(\`$L\`$22:\`$L\`$71\)\)\*In_NDA"
                    if ($fEl.Value -match $pat) {
                        $fEl.Value = $fEl.Value -replace $pat, "(N(L$rn)/SUM(`$L`$22:`$L`$71))*In_NDA"
                        $setupPatched++
                    }
                }
            }
        }
    }
    if ($setupPatched -ne 50) {
        throw "Expected 50 Setup!M22:M71 cells patched, got $setupPatched"
    }
    Sort-WorksheetChildren $setupDoc.Root
    Write-Host "  [3/6] Setup: guarded $setupPatched Stg_NDA formulas (M22:M71)"

    # 4. Patch Costs!V1 ("v30") and Costs!H (all cost sections)
    $costsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $costsSd = $costsDoc.Root.Element($NsM + "sheetData")
    $r1 = $costsSd.Elements($NsM + "row") | Where-Object { $_.Attribute("r").Value -eq "1" } | Select-Object -First 1
    if ($null -eq $r1) {
        $r1 = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("row"), (New-Object System.Xml.Linq.XAttribute("r", "1")))
        $costsSd.AddFirst($r1)
    }
    $cV1 = $r1.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "V1" } | Select-Object -First 1
    if ($null -eq $cV1) {
        $cV1 = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"), (New-Object System.Xml.Linq.XAttribute("r", "V1")))
        $r1.Add($cV1)
    }
    $cV1.RemoveNodes()
    $cV1.SetAttributeValue("t", "s")
    $cV1.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$v30Idx)))

    $costsHPatched = 0
    $costsHUnmatched = 0
    $hRegex = [regex]'IF\(T(\d+)>0,INDEX\(Rev_StgLots,T\1\),Rev_TotLots\),IF\(F\1="",1,F\1\)\)'
    foreach ($row in $costsSd.Elements($NsM + "row")) {
        foreach ($c in $row.Elements($NsM + "c")) {
            $ref = $c.Attribute("r").Value
            if ($ref -notmatch '^H\d+$') { continue }
            $fEl = $c.Element($NsM + "f")
            if ($null -eq $fEl -or [string]::IsNullOrEmpty($fEl.Value)) { continue }
            if ($fEl.Value -match 'INDEX\(Rev_StgLots,') {
                $newF = $hRegex.Replace($fEl.Value, 'IF(T$1>0,N(INDEX(Rev_StgLots,T$1)),N(Rev_TotLots)),IF(F$1="",1,N(F$1)))')
                if ($newF -ne $fEl.Value) {
                    $fEl.Value = $newF
                    $costsHPatched++
                } else {
                    Write-Host "    UNMATCHED Costs!$ref = $($fEl.Value)"
                    $costsHUnmatched++
                }
            }
        }
    }
    if ($costsHUnmatched -gt 0) {
        throw "Found $costsHUnmatched unmatched Costs!H Rev_StgLots formulas"
    }
    if ($costsHPatched -lt 20) {
        throw "Expected >= 20 Costs!H master/standalone formulas patched, got $costsHPatched"
    }
    Sort-WorksheetChildren $costsDoc.Root
    Write-Host "  [4/6] Costs: set V1='v30', guarded $costsHPatched Col H formulas"

    # 5. Patch Stage Summary!E6:E17
    $ssDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Stage Summary"]))
    $ssPatched = 0
    foreach ($row in $ssDoc.Root.Element($NsM + "sheetData").Elements($NsM + "row")) {
        $rn = [int]$row.Attribute("r").Value
        if ($rn -lt 6 -or $rn -gt 17) { continue }
        foreach ($c in $row.Elements($NsM + "c")) {
            if ($c.Attribute("r").Value -eq "E$rn") {
                $fEl = $c.Element($NsM + "f")
                if ($null -ne $fEl) {
                    $newF = [regex]::Replace($fEl.Value, 'IF\((Loans!H\d+="Y"),Revenue!(G\d+),0\)', 'IF($1,N(Revenue!$2),0)')
                    if ($newF -ne $fEl.Value) {
                        $fEl.Value = $newF
                        $ssPatched++
                    }
                }
            }
        }
    }
    if ($ssPatched -ne 12) {
        throw "Expected 12 Stage Summary!E6:E17 formulas patched, got $ssPatched"
    }
    Sort-WorksheetChildren $ssDoc.Root
    Write-Host "  [5/6] Stage Summary: guarded $ssPatched Avg Price formulas (E6:E17)"

    # 6. Patch Calc timing formulas (raw XML regex for speed + XmlReader check)
    $calcRaw = Read-ZipText $zin $sheetPaths["Calc"]
    $cCostI = 0; $cCostJ = 0; $cRevL = 0; $cRevM = 0
    $calcRaw = [regex]::Replace($calcRaw, '<f>MAX\(1,N\(Costs!I(\d+)\)\)</f>', {
        param($m); $script:cCostI++; return "<f>IFERROR(MAX(1,N(Costs!I$($m.Groups[1].Value))),1)</f>"
    })
    $calcRaw = [regex]::Replace($calcRaw, '<f>MAX\(1,N\(Costs!J(\d+)\)\)</f>', {
        param($m); $script:cCostJ++; return "<f>IFERROR(MAX(1,N(Costs!J$($m.Groups[1].Value))),1)</f>"
    })
    $calcRaw = [regex]::Replace($calcRaw, '<f>MAX\(1,N\(Revenue!L(\d+)\)\)</f>', {
        param($m); $script:cRevL++; return "<f>IFERROR(MAX(1,N(Revenue!L$($m.Groups[1].Value))),1)</f>"
    })
    $calcRaw = [regex]::Replace($calcRaw, '<f>MAX\(1,N\(Revenue!M(\d+)\)\)</f>', {
        param($m); $script:cRevM++; return "<f>IFERROR(MAX(1,N(Revenue!M$($m.Groups[1].Value))),1)</f>"
    })
    $calcTotal = $cCostI + $cCostJ + $cRevL + $cRevM
    if ($calcTotal -lt 2500) {
        throw "Expected > 2500 Calc timing formulas wrapped, got $calcTotal (I=$cCostI, J=$cCostJ, L=$cRevL, M=$cRevM)"
    }
    $calcBytes = $Utf8NoBom.GetBytes($calcRaw)
    Assert-XmlWellFormed $calcBytes "Calc"
    Write-Host "  [6/6] Calc: wrapped $calcTotal timing formulas (Costs!I=$cCostI, J=$cCostJ, Rev!L=$cRevL, M=$cRevM)"

    # 7. Expand Lots tab 10:1509 -> 10:5009 (raw XML slice + StringBuilder + XmlReader check)
    $lotsRaw = Read-ZipText $zin $sheetPaths["Lots"]
    if ($lotsRaw -notmatch '<dimension ref="A1:K1510"/>') {
        throw "Unexpected Lots dimension tag"
    }
    $lotsRaw = $lotsRaw.Replace('<dimension ref="A1:K1510"/>', '<dimension ref="A1:K5010"/>')

    # Update Row 5 summary formulas (1509 -> 5009)
    $row5Patched = 0
    foreach ($pair in @(
        @('COUNTA(D10:D1509)', 'COUNTA(D10:D5009)'),
        @('SUM(E10:E1509)', 'SUM(E10:E5009)'),
        @('SUM(F10:F1509)', 'SUM(F10:F5009)'),
        @('SUM(H10:H1509)', 'SUM(H10:H5009)'),
        @('SUM(I10:I1509)', 'SUM(I10:I5009)'),
        @('COUNTIF(J10:J1509,"Sold")', 'COUNTIF(J10:J5009,"Sold")'),
        @('COUNTIF(J10:J1509,"Settled")', 'COUNTIF(J10:J5009,"Settled")')
    )) {
        if (-not $lotsRaw.Contains($pair[0])) {
            throw "Expected Lots Row 5 formula fragment not found: $($pair[0])"
        }
        $lotsRaw = $lotsRaw.Replace($pair[0], $pair[1])
        $row5Patched++
    }

    # Update dataValidations (1509 -> 5009)
    $lotsRaw = $lotsRaw.Replace('sqref="B10:B1509"', 'sqref="B10:B5009"')
    $lotsRaw = $lotsRaw.Replace('sqref="J10:J1509"', 'sqref="J10:J5009"')
    $lotsRaw = $lotsRaw.Replace('sqref="D10:D1509"', 'sqref="D10:D5009"')
    $lotsRaw = $lotsRaw.Replace('COUNTIF($D$10:$D$1509,D10)&lt;=1', 'COUNTIF($D$10:$D$5009,D10)&lt;=1')

    # Update Row 1509 from bottom-border styles to interior styles
    $r1509Idx = $lotsRaw.IndexOf('<row r="1509"')
    $r1510Idx = $lotsRaw.IndexOf('<row r="1510"')
    $sdEndIdx = $lotsRaw.IndexOf('</sheetData>')
    if ($r1509Idx -lt 0 -or $r1510Idx -le $r1509Idx -or $sdEndIdx -le $r1510Idx) {
        throw "Failed to locate Lots row 1509 / 1510 / </sheetData> markers"
    }
    $r1509Chunk = $lotsRaw.Substring($r1509Idx, $r1510Idx - $r1509Idx)
    foreach ($sp in @(
        @('r="B1509" s="577"', 'r="B1509" s="575"'),
        @('r="C1509" s="578"', 'r="C1509" s="114"'),
        @('r="D1509" s="578"', 'r="D1509" s="114"'),
        @('r="E1509" s="579"', 'r="E1509" s="110"'),
        @('r="F1509" s="580"', 'r="F1509" s="122"'),
        @('r="G1509" s="494"', 'r="G1509" s="116"'),
        @('r="H1509" s="580"', 'r="H1509" s="122"'),
        @('r="I1509" s="494"', 'r="I1509" s="116"'),
        @('r="J1509" s="578"', 'r="J1509" s="114"'),
        @('r="K1509" s="581"', 'r="K1509" s="576"')
    )) {
        if (-not $r1509Chunk.Contains($sp[0])) {
            throw "Expected Lots row 1509 cell style not found: $($sp[0])"
        }
        $r1509Chunk = $r1509Chunk.Replace($sp[0], $sp[1])
    }

    # Verify max shared formula si before row 1510 is 47
    $before1510 = $lotsRaw.Substring(0, $r1510Idx)
    $siMatches = [regex]::Matches($before1510, 'si="(\d+)"')
    $maxSi = 0
    foreach ($m in $siMatches) {
        $v = [int]$m.Groups[1].Value
        if ($v -gt $maxSi) { $maxSi = $v }
    }
    if ($maxSi -ne 47) {
        throw "Expected max shared formula si on Lots to be 47, found $maxSi"
    }

    # Build rows 1510..5009 + empty trailing row 5010
    $lotsSb = New-Object System.Text.StringBuilder(3500000)
    $siNext = 48
    $siG = 0; $siI = 0
    for ($r = 1510; $r -le 5009; $r++) {
        $offset = ($r - 1510) % 64
        $isMaster = ($offset -eq 0)
        if ($isMaster) {
            $rEnd = [Math]::Min($r + 63, 5009)
            $siG = $siNext; $siNext++
            $siI = $siNext; $siNext++
        }
        $isLast = ($r -eq 5009)
        $sB = if ($isLast) { 577 } else { 575 }
        $sC = if ($isLast) { 578 } else { 114 }
        $sD = if ($isLast) { 578 } else { 114 }
        $sE = if ($isLast) { 579 } else { 110 }
        $sF = if ($isLast) { 580 } else { 122 }
        $sG = if ($isLast) { 494 } else { 116 }
        $sH = if ($isLast) { 580 } else { 122 }
        $sI = if ($isLast) { 494 } else { 116 }
        $sJ = if ($isLast) { 578 } else { 114 }
        $sK = if ($isLast) { 581 } else { 576 }

        [void]$lotsSb.Append("<row r=`"$r`" ht=`"15`" customHeight=`"1`">")
        [void]$lotsSb.Append("<c r=`"B$r`" s=`"$sB`"/>")
        [void]$lotsSb.Append("<c r=`"C$r`" s=`"$sC`"/>")
        [void]$lotsSb.Append("<c r=`"D$r`" s=`"$sD`"/>")
        [void]$lotsSb.Append("<c r=`"E$r`" s=`"$sE`"/>")
        [void]$lotsSb.Append("<c r=`"F$r`" s=`"$sF`"/>")
        if ($isMaster) {
            [void]$lotsSb.Append("<c r=`"G$r`" s=`"$sG`"><f t=`"shared`" ref=`"G$r`:G$rEnd`" si=`"$siG`">IF(N(E$r)=0,`"`",N(F$r)/E$r)</f><v/></c>")
        } else {
            [void]$lotsSb.Append("<c r=`"G$r`" s=`"$sG`"><f t=`"shared`" si=`"$siG`"/><v/></c>")
        }
        [void]$lotsSb.Append("<c r=`"H$r`" s=`"$sH`"/>")
        if ($isMaster) {
            [void]$lotsSb.Append("<c r=`"I$r`" s=`"$sI`"><f t=`"shared`" ref=`"I$r`:I$rEnd`" si=`"$siI`">IF(AND(F$r=`"`",H$r=`"`"),`"`",N(F$r)-N(H$r))</f><v/></c>")
        } else {
            [void]$lotsSb.Append("<c r=`"I$r`" s=`"$sI`"><f t=`"shared`" si=`"$siI`"/><v/></c>")
        }
        [void]$lotsSb.Append("<c r=`"J$r`" s=`"$sJ`"/>")
        [void]$lotsSb.Append("<c r=`"K$r`" s=`"$sK`"/>")
        [void]$lotsSb.Append("</row>")
    }
    [void]$lotsSb.Append('<row r="5010" ht="15" customHeight="1"/>')

    $lotsNewRaw = $lotsRaw.Substring(0, $r1509Idx) + $r1509Chunk + $lotsSb.ToString() + $lotsRaw.Substring($sdEndIdx)
    $lotsBytes = $Utf8NoBom.GetBytes($lotsNewRaw)
    Assert-XmlWellFormed $lotsBytes "Lots"
    Write-Host "  [7/7] Lots: expanded to 5,000 rows (10:5009), row5=$row5Patched replacements, maxSi=$($siNext - 1)"

    # Collect patched bytes
    $patched = @{
        "xl/workbook.xml"             = To-XmlBytes $wbDoc
        "xl/sharedStrings.xml"        = To-XmlBytes $sstDoc
        $sheetPaths["Setup"]          = To-XmlBytes $setupDoc
        $sheetPaths["Costs"]          = To-XmlBytes $costsDoc
        $sheetPaths["Stage Summary"]  = To-XmlBytes $ssDoc
        $sheetPaths["Calc"]           = $calcBytes
        $sheetPaths["Lots"]           = $lotsBytes
    }
    foreach ($k in $patched.Keys) {
        Assert-XmlWellFormed $patched[$k] $k
    }

    # Write output ZIP preserving all untouched entries byte-for-byte
    if (Test-Path $DstXlsx) { Remove-Item $DstXlsx -Force }
    $fsOut = [System.IO.File]::Create($DstXlsx)
    $zout = New-Object System.IO.Compression.ZipArchive($fsOut, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entry in $zin.Entries) {
            $newEntry = $zout.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
            $newEntry.LastWriteTime = $entry.LastWriteTime
            $outStream = $newEntry.Open()
            try {
                if ($patched.ContainsKey($entry.FullName)) {
                    $b = $patched[$entry.FullName]
                    $outStream.Write($b, 0, $b.Length)
                } else {
                    $inStream = $entry.Open()
                    try { $inStream.CopyTo($outStream) } finally { $inStream.Close() }
                }
            } finally {
                $outStream.Close()
            }
        }
    } finally {
        $zout.Dispose()
        $fsOut.Close()
    }
    Write-Host "SUCCESS: Built $DstXlsx"
} finally {
    $zin.Dispose()
    $fsIn.Close()
}
