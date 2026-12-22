# ==============================================================================
# build_v35.ps1 - Pure-ASCII OOXML Patcher: v34.xlsx -> v35.xlsx
# 1. Setup: 10-yr Complex Escalation (Yr 1-10; Yr 11-20 flat tail), hide Mode R18,
#    scrub last 2 'NH Feaso' inline strings -> 'xFEASO'.
# 2. Calc: rows 1865-1870 MIN(20,INT(( -> MIN(10,INT(( (24 shared masters).
# 3. Right borders + unhidden spacer cols on Revenue (W), Lots (L),
#    Standard Fees (J border + L spacer), Critical Path (U border + IM spacer).
# 4. Cashflow: View dropdown (E5: Category|GL|Line), Rows 405-656 Grouped
#    Stage-by-Stage Breakdown (Option B), Rows 660-961 on-demand Line View block.
# 5. Costs!V1 -> 'v35'. Never uses openpyxl. Strict CT_Worksheet order.
# ==============================================================================
$ErrorActionPreference = "Stop"

$Root    = "c:\Projects\land-feaso-sidebar"
$SrcXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v34.xlsx"
$DstXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v35.xlsx"

if (-not (Test-Path $SrcXlsx)) { throw "Source template not found: $SrcXlsx" }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$NsM       = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NsR       = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$NsRels    = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/package/2006/relationships"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$CtOrder = @(
    "sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData",
    "sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter",
    "sortState","dataConsolidate","customSheetViews","mergeCells","phoneticPr",
    "conditionalFormatting","dataValidations","hyperlinks","printOptions",
    "pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks",
    "customProperties","cellWatches","ignoredErrors","smartTags","drawing",
    "legacyDrawing","legacyDrawingHF","drawingHF","picture","oleObjects",
    "controls","webPublishItems","tableParts","extLst"
)

function Col-Letter([int]$idx) {
    $s = ""
    while ($idx -gt 0) {
        $m = ($idx - 1) % 26
        $s = [char](65 + $m) + $s
        $idx = [int][math]::Floor(($idx - 1) / 26)
    }
    return $s
}

function Read-ZipText($zip, [string]$entryName) {
    $e = $zip.GetEntry($entryName)
    if ($null -eq $e) { throw "Missing ZIP entry: $entryName" }
    $sr = New-Object System.IO.StreamReader($e.Open(), $Utf8NoBom)
    $t = $sr.ReadToEnd()
    $sr.Close()
    return $t
}

function To-XmlBytes([System.Xml.Linq.XDocument]$doc) {
    $ms = New-Object System.IO.MemoryStream
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = $Utf8NoBom
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false
    $xw = [System.Xml.XmlWriter]::Create($ms, $settings)
    $doc.Save($xw)
    $xw.Flush()
    $xw.Close()
    return $ms.ToArray()
}

function Assert-XmlWellFormed([byte[]]$bytes, [string]$label) {
    $txt = $Utf8NoBom.GetString($bytes)
    try { [void][System.Xml.Linq.XDocument]::Parse($txt) }
    catch { throw "Malformed XML produced for ${label}: $($_.Exception.Message)" }
}

function Sort-WorksheetChildren([System.Xml.Linq.XElement]$root) {
    $children = @($root.Elements())
    $sorted = $children | Sort-Object {
        $i = [array]::IndexOf($CtOrder, $_.Name.LocalName)
        if ($i -lt 0) { 999 } else { $i }
    }
    $root.RemoveNodes()
    foreach ($el in $sorted) { $root.Add($el) }
}

function New-Elem([string]$localName, [hashtable]$attrs = @{}, [string]$text = $null) {
    $el = New-Object System.Xml.Linq.XElement($NsM + $localName)
    foreach ($k in $attrs.Keys) { $el.SetAttributeValue($k, [string]$attrs[$k]) }
    if ($null -ne $text) { $el.Value = $text }
    return $el
}

function New-CellStr([string]$ref, [int]$s, [int]$siIdx) {
    $c = New-Elem "c" @{ r = $ref; s = $s; t = "s" }
    $c.Add((New-Elem "v" @{} ([string]$siIdx)))
    return $c
}

function New-CellF([string]$ref, [int]$s, [string]$formula, [string]$t = $null) {
    $attrs = @{ r = $ref; s = $s }
    if ($null -ne $t) { $attrs["t"] = $t }
    $c = New-Elem "c" $attrs
    $c.Add((New-Elem "f" @{} $formula))
    return $c
}

function New-CellBlank([string]$ref, [int]$s) {
    return New-Elem "c" @{ r = $ref; s = $s }
}

function Set-ColSpacer($colsEl, [int]$spacerCol, [string]$spacerWidth = "2.5") {
    # Rebuild cols element splitting any range containing $spacerCol into:
    #   <spacerCol (hidden=0), spacerCol (width=$spacerWidth, visible), >spacerCol (original)
    $orig = @($colsEl.Elements($NsM + "col"))
    $newCols = New-Object System.Collections.Generic.List[System.Xml.Linq.XElement]
    $placed = $false
    foreach ($co in $orig) {
        $mn = [int]$co.Attribute("min").Value
        $mx = [int]$co.Attribute("max").Value
        if ($spacerCol -lt $mn -or $spacerCol -gt $mx) {
            $newCols.Add($co)
            continue
        }
        $placed = $true
        if ($mn -lt $spacerCol) {
            $left = New-Object System.Xml.Linq.XElement($co)
            $left.SetAttributeValue("min", [string]$mn)
            $left.SetAttributeValue("max", [string]($spacerCol - 1))
            $newCols.Add($left)
        }
        $mid = New-Elem "col" @{ min = [string]$spacerCol; max = [string]$spacerCol; width = $spacerWidth; customWidth = "1" }
        $newCols.Add($mid)
        if ($mx -gt $spacerCol) {
            $right = New-Object System.Xml.Linq.XElement($co)
            $right.SetAttributeValue("min", [string]($spacerCol + 1))
            $right.SetAttributeValue("max", [string]$mx)
            $newCols.Add($right)
        }
    }
    if (-not $placed) {
        $newCols.Add((New-Elem "col" @{ min = [string]$spacerCol; max = [string]$spacerCol; width = $spacerWidth; customWidth = "1" }))
    }
    $colsEl.RemoveNodes()
    $sorted = $newCols | Sort-Object { [int]$_.Attribute("min").Value }
    foreach ($nc in $sorted) { $colsEl.Add($nc) }
}

Write-Host "Opening source template: $SrcXlsx"
$fsIn = [System.IO.File]::Open($SrcXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zin  = New-Object System.IO.Compression.ZipArchive($fsIn, [System.IO.Compression.ZipArchiveMode]::Read)

try {
    $wbDoc     = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/workbook.xml"))
    $wbRelsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/_rels/workbook.xml.rels"))
    $ridMap = @{}
    foreach ($rel in $wbRelsDoc.Root.Elements($NsRels + "Relationship")) {
        $ridMap[$rel.Attribute("Id").Value] = $rel.Attribute("Target").Value.TrimStart("/")
    }
    $sheetPaths = @{}
    foreach ($sh in $wbDoc.Descendants($NsM + "sheet")) {
        $t = $ridMap[$sh.Attribute($NsR + "id").Value]
        if (-not $t.StartsWith("xl/")) { $t = "xl/" + $t }
        $sheetPaths[$sh.Attribute("name").Value] = $t
    }

    # 1. sharedStrings.xml
    $sstDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/sharedStrings.xml"))
    $strMap = @{}
    $strCount = 0
    foreach ($si in $sstDoc.Root.Elements($NsM + "si")) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($te in $si.Descendants($NsM + "t")) { [void]$sb.Append($te.Value) }
        $s = $sb.ToString()
        if (-not $strMap.ContainsKey($s)) { $strMap[$s] = $strCount }
        $strCount++
    }
    function Add-S([string]$val) {
        if ($script:strMap.ContainsKey($val)) { return $script:strMap[$val] }
        $idx = $script:strCount
        $si = New-Object System.Xml.Linq.XElement($NsM + "si")
        $t  = New-Object System.Xml.Linq.XElement($NsM + "t")
        if ($val.StartsWith(" ") -or $val.EndsWith(" ")) {
            $t.SetAttributeValue([System.Xml.Linq.XNamespace]::Xml + "space", "preserve")
        }
        $t.Value = $val
        $si.Add($t)
        $script:sstDoc.Root.Add($si)
        $script:strMap[$val] = $idx
        $script:strCount++
        return $idx
    }

    $idxV35     = Add-S "v35"
    $idxViewLbl = Add-S "View:"
    $idxGL      = Add-S "GL"
    $idxCfNote  = Add-S "<- Stage filter (C5) & View (E5: Category | GL | Line). Switch views or filter via the xFEASO sidebar."
    $idxStgHdr  = Add-S "STAGE-BY-STAGE CASH FLOW BREAKDOWN  (active stages when 'All stages' selected - Revenue, Dev Costs & Net CF per stage)"
    $idxStgRev  = Add-S "  Gross sales revenue (inc GST)"
    $idxStgCost = Add-S "  Development costs (exc GST)"
    $idxStgNet  = Add-S "  Stage net cash flow (before finance/GST)"
    $idxLnHdr   = Add-S "LINE-ITEM MONTHLY CASH FLOW  (live links to Calc for active non-zero cost & revenue lines)"
    $idxLnCat   = Add-S "Category"
    $idxLnItem  = Add-S "Line Item"
    $idxLnTot   = Add-S "Total ($)"
    $idxLnMeta  = Add-S "GL / Stage"
    Write-Host "  [1/8] sharedStrings.xml: v35=$idxV35 total=$strCount"

    # 2. styles.xml - add charcoal right="medium" outer borders for Standard Fees & Critical Path
    $stDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/styles.xml"))
    $bordersEl = $stDoc.Root.Element($NsM + "borders")
    $bdBase = @($bordersEl.Elements($NsM + "border")).Count

    function New-Border([string]$l, [string]$lClr, [string]$r, [string]$rClr, [string]$t, [string]$tClr, [string]$b, [string]$bClr) {
        $bd = New-Elem "border"
        $mkSide = { param($tag, $st, $clr)
            $el = New-Elem $tag
            if ($st) { $el.SetAttributeValue("style", $st); $el.Add((New-Elem "color" @{ rgb = $clr })) }
            return $el
        }
        $bd.Add((& $mkSide "left"   $l $lClr))
        $bd.Add((& $mkSide "right"  $r $rClr))
        $bd.Add((& $mkSide "top"    $t $tClr))
        $bd.Add((& $mkSide "bottom" $b $bClr))
        $bd.Add((New-Elem "diagonal"))
        $bordersEl.Add($bd)
        $id = $script:bdBase
        $script:bdBase++
        return $id
    }

    $bSfHdrR  = New-Border "" "" "medium" "FF1F1F1F" "" "" "thin" "FFA6A6A6"
    $bSfDatR  = New-Border "thin" "FFD0D0D0" "medium" "FF1F1F1F" "thin" "FFD0D0D0" "thin" "FFD0D0D0"
    $bCpR     = New-Border "" "" "medium" "FF1F1F1F" "" "" "" ""
    $bCpRB    = New-Border "" "" "medium" "FF1F1F1F" "" "" "medium" "FF1F1F1F"
    $bordersEl.SetAttributeValue("count", [string]$bdBase)

    $cellXfs = $stDoc.Root.Element($NsM + "cellXfs")
    $xfBase = @($cellXfs.Elements($NsM + "xf")).Count
    $origXfs = @($cellXfs.Elements($NsM + "xf"))

    function Clone-XfWithBorder([int]$srcId, [int]$newBdId) {
        $x = New-Object System.Xml.Linq.XElement($origXfs[$srcId])
        $x.SetAttributeValue("borderId", [string]$newBdId)
        $x.SetAttributeValue("applyBorder", "1")
        $cellXfs.Add($x)
        $id = $script:xfBase
        $script:xfBase++
        return $id
    }

    $sSfHdrR  = Clone-XfWithBorder 40  $bSfHdrR
    $sSfDatR  = Clone-XfWithBorder 43  $bSfDatR
    $sCpR     = Clone-XfWithBorder 629 $bCpR
    $sCpRB    = Clone-XfWithBorder 629 $bCpRB
    $cellXfs.SetAttributeValue("count", [string]$xfBase)
    Write-Host "  [2/8] styles.xml: borders=$bdBase cellXfs=$xfBase (sfHdr=$sSfHdrR sfDat=$sSfDatR cpR=$sCpR cpRB=$sCpRB)"

    # 3. Costs!V1 -> v35
    $coDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $coV1 = $coDoc.Root.Element($NsM + "sheetData").Descendants($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "V1" } | Select-Object -First 1
    $coV1.SetAttributeValue("t", "s")
    $coV1.Element($NsM + "v").Value = [string]$idxV35
    Write-Host "  [3/8] Costs!V1 -> 'v35'"

    # 4. workbook.xml defined names (Esc_Mat_* 10 yrs + CF_View)
    $dnsEl = $wbDoc.Root.Element($NsM + "definedNames")
    $escUpdates = @{
        "Esc_Mat_Resi"  = "Setup!`$H`$9:`$Q`$9"
        "Esc_Mat_Sup"   = "Setup!`$H`$10:`$Q`$10"
        "Esc_Mat_Prof"  = "Setup!`$H`$11:`$Q`$11"
        "Esc_Mat_Civil" = "Setup!`$H`$12:`$Q`$12"
        "Esc_Mat_Stat"  = "Setup!`$H`$13:`$Q`$13"
        "Esc_Mat_Other" = "Setup!`$H`$14:`$Q`$14"
    }
    foreach ($nm in $escUpdates.Keys) {
        $el = $dnsEl.Elements($NsM + "definedName") | Where-Object { $_.Attribute("name").Value -eq $nm } | Select-Object -First 1
        if ($null -ne $el) { $el.Value = $escUpdates[$nm] }
        else { throw "Missing defined name $nm" }
    }
    $cfViewDn = $dnsEl.Elements($NsM + "definedName") | Where-Object { $_.Attribute("name").Value -eq "CF_View" } | Select-Object -First 1
    if ($null -ne $cfViewDn) { $cfViewDn.Value = "Cashflow!`$E`$5" }
    else { $dnsEl.Add((New-Elem "definedName" @{ name = "CF_View" } "Cashflow!`$E`$5")) }
    Write-Host "  [4/8] workbook.xml: Esc_Mat_* shrunk to H:Q (10 yrs) + CF_View added"

    # 5. Calc rows 1865-1870: MIN(20,INT(( -> MIN(10,INT(( (24 shared masters)
    $calcRaw = Read-ZipText $zin $sheetPaths["Calc"]
    $cEsc = 0
    $calcRaw = [regex]::Replace($calcRaw, 'MIN\(20,INT\(\(([A-Z]+\$3-2\))/12\)\+1\)', {
        param($m)
        $script:cEsc++
        return "MIN(10,INT(($($m.Groups[1].Value)/12)+1)"
    })
    if ($cEsc -ne 24) { throw "Expected 24 Calc escalation MIN(20,...) masters, got $cEsc" }
    $calcBytes = $Utf8NoBom.GetBytes($calcRaw)
    Assert-XmlWellFormed $calcBytes "Calc"
    Write-Host "  [5/8] Calc: $cEsc escalation masters updated to 10-yr flat tail"

    # 6. Setup: 10-yr Escalation box, hide R18 (Project Mode), scrub 'NH Feaso' -> 'xFEASO'
    $setDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Setup"]))
    $setRoot = $setDoc.Root
    $setMc = $setRoot.Element($NsM + "mergeCells")
    foreach ($mc in @($setMc.Elements($NsM + "mergeCell"))) {
        if ($mc.Attribute("ref").Value -eq "N4:AA4") {
            $mc.SetAttributeValue("ref", "N4:Q4")
        }
    }
    # Hide cols R:AA (18..27) permanently
    foreach ($co in @($setRoot.Element($NsM + "cols").Elements($NsM + "col"))) {
        $mn = [int]$co.Attribute("min").Value
        $mx = [int]$co.Attribute("max").Value
        if ($mn -ge 18 -and $mx -le 27) { $co.SetAttributeValue("hidden", "1") }
    }
    # Update N4, F15, and Sidebar Control text; hide Row 18
    $setSd = $setRoot.Element($NsM + "sheetData")
    $r18 = $setSd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq 18 } | Select-Object -First 1
    if ($null -ne $r18) { $r18.SetAttributeValue("hidden", "1") }

    $enDash = [char]0x2013
    foreach ($tEl in $setSd.Descendants($NsM + "t")) {
        if ($tEl.Value -match 'YEARS 7.*20') {
            $tEl.Value = "COMPLEX ANNUAL ESCALATION MATRIX (YEARS 7${enDash}10)"
        } elseif ($tEl.Value -match 'NH Feaso sidebar\. Complex') {
            $tEl.Value = "Toggle Simple / Complex in the xFEASO sidebar. Complex compounds monthly; Years 11${enDash}20 carry forward Year 10's rate."
        } elseif ($tEl.Value -match 'Horizon, Mode, Stages & Escalation Mode are toggled in the NH Feaso sidebar') {
            $tEl.Value = "Horizon, Stages & Escalation Mode are toggled in the xFEASO sidebar. Contingency & Commissions live on Costs."
        } elseif ($tEl.Value -match 'NH Feaso') {
            $tEl.Value = $tEl.Value.Replace("NH Feaso", "xFEASO")
        }
    }
    # Update CF sqref H9:AA14 -> H9:Q14
    foreach ($cf in $setRoot.Elements($NsM + "conditionalFormatting")) {
        if ($cf.Attribute("sqref").Value -eq "H9:AA14") {
            $cf.SetAttributeValue("sqref", "H9:Q14")
        }
    }
    Sort-WorksheetChildren $setRoot
    Write-Host "  [6/8] Setup: 10-yr Escalation box (N4:Q4), R18 hidden, NH Feaso scrubbed"

    # 7. Right-hand borders + unhidden spacer cols (Revenue, Lots, Standard Fees, Critical Path)
    $revDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Revenue"]))
    Set-ColSpacer ($revDoc.Root.Element($NsM + "cols")) 23 "2.5"   # Col W spacer after V
    Sort-WorksheetChildren $revDoc.Root

    $lotDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Lots"]))
    Set-ColSpacer ($lotDoc.Root.Element($NsM + "cols")) 12 "2.5"   # Col L spacer after K
    Sort-WorksheetChildren $lotDoc.Root

    $sfDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Standard Fees"]))
    $sfJUpd = 0
    foreach ($c in $sfDoc.Root.Element($NsM + "sheetData").Descendants($NsM + "c")) {
        $ref = $c.Attribute("r").Value
        if ($ref -match '^J\d+$') {
            $sa = $c.Attribute("s")
            if ($null -ne $sa) {
                if ($sa.Value -eq "40") { $sa.Value = [string]$sSfHdrR; $sfJUpd++ }
                elseif ($sa.Value -eq "43") { $sa.Value = [string]$sSfDatR; $sfJUpd++ }
            }
        }
    }
    Set-ColSpacer ($sfDoc.Root.Element($NsM + "cols")) 12 "2.5"    # Col L spacer after hidden K
    Sort-WorksheetChildren $sfDoc.Root

    $cpDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Critical Path"]))
    foreach ($c in $cpDoc.Root.Element($NsM + "sheetData").Descendants($NsM + "c")) {
        $ref = $c.Attribute("r").Value
        if ($ref -match '^U(\d+)$') {
            $rn = [int]$Matches[1]
            if ($rn -ge 40 -and $rn -le 88) { $c.SetAttributeValue("s", [string]$sCpR) }
            elseif ($rn -eq 89) { $c.SetAttributeValue("s", [string]$sCpRB) }
        }
    }
    Set-ColSpacer ($cpDoc.Root.Element($NsM + "cols")) 247 "2.5"   # Col IM spacer after IL
    Sort-WorksheetChildren $cpDoc.Root
    Write-Host "  [7/8] Borders & spacers: Revenue(W), Lots(L), StdFees(J:$sfJUpd + L), CritPath(U + IM)"

    # 8. Cashflow: View dropdown (E5), Rows 405-656 Grouped Stage Breakdown, Rows 660-961 Line placeholder
    $cfDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Cashflow"]))
    $cfRoot = $cfDoc.Root
    $cfSd = $cfRoot.Element($NsM + "sheetData")
    $cfRoot.Element($NsM + "dimension").SetAttributeValue("ref", "A1:IP961")

    # Update Row 5 with D5='View:', E5='GL', updated K5 note
    $cfR5 = $cfSd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq 5 } | Select-Object -First 1
    if ($null -eq $cfR5) { throw "Cashflow row 5 not found" }
    $r5Cells = @{}
    foreach ($c in @($cfR5.Elements($NsM + "c"))) { $r5Cells[$c.Attribute("r").Value] = $c }
    if ($r5Cells.ContainsKey("D5")) { $r5Cells["D5"].Remove() }
    if ($r5Cells.ContainsKey("E5")) { $r5Cells["E5"].Remove() }
    $cD5 = New-CellStr "D5" 34 $idxViewLbl
    $cE5 = New-CellStr "E5" 43 $idxGL
    # Insert D5 & E5 right after C5 to keep ascending column order
    $cC5 = $r5Cells["C5"]
    $cC5.AddAfterSelf($cE5)
    $cC5.AddAfterSelf($cD5)
    if ($r5Cells.ContainsKey("K5")) {
        $k5 = $r5Cells["K5"]
        $k5.SetAttributeValue("t", "s")
        $kv = $k5.Element($NsM + "v")
        if ($null -eq $kv) { $kv = New-Elem "v"; $k5.Add($kv) }
        $kv.Value = [string]$idxCfNote
    }

    # Add DataValidation for E5 ("Category,GL,Line")
    $cfDvs = $cfRoot.Element($NsM + "dataValidations")
    if ($null -eq $cfDvs) { $cfDvs = New-Elem "dataValidations"; $cfRoot.Add($cfDvs) }
    $e5Dv = New-Elem "dataValidation" @{ type = "list"; allowBlank = "0"; showInputMessage = "1"; showErrorMessage = "1"; sqref = "E5" }
    $e5Dv.Add((New-Elem "formula1" @{} '"Category,GL,Line"'))
    $cfDvs.Add($e5Dv)
    $cfDvs.SetAttributeValue("count", [string](@($cfDvs.Elements($NsM + "dataValidation")).Count))

    # Append Rows 405..656 (Grouped Stage-by-Stage Breakdown, Option B)
    function Add-CfRow([int]$rn, [hashtable]$attrs = @{}) {
        $attrs["r"] = [string]$rn
        $r = New-Elem "row" $attrs
        $cfSd.Add($r)
        return $r
    }

    $r405 = Add-CfRow 405 @{ ht = "18"; customHeight = "1" }
    $r405.Add((New-CellStr "B405" 35 $idxStgHdr))
    for ($ci = 3; $ci -le 9; $ci++) { $r405.Add((New-CellBlank "$(Col-Letter $ci)405" 36)) }
    [void](Add-CfRow 406 @{ ht = "6"; customHeight = "1" })

    # Cache column letters 11..250 (K..IP)
    $mCols = @()
    for ($ci = 11; $ci -le 250; $ci++) { $mCols += (Col-Letter $ci) }

    for ($s = 1; $s -le 50; $s++) {
        $base = 407 + ($s - 1) * 5
        $hAttr = @{ ht = "16"; customHeight = "1" }
        $rAttr = @{ ht = "15"; customHeight = "1" }
        $spAttr = @{ ht = "7"; customHeight = "1" }
        if ($s -gt 10) { $hAttr["hidden"] = "1"; $rAttr["hidden"] = "1"; $spAttr["hidden"] = "1" }

        $rh = Add-CfRow $base $hAttr
        $rh.Add((New-CellF "C$base" 15 "INDEX(StgName,$s)" "str"))

        $rRev = Add-CfRow ($base + 1) $rAttr
        $rRev.Add((New-CellStr "C$($base + 1)" 10 $idxStgRev))
        $rRev.Add((New-CellF "I$($base + 1)" 139 "SUM(K$($base + 1):IP$($base + 1))"))
        $revSrc = 9 + $s
        foreach ($cl in $mCols) { $rRev.Add((New-CellF "$cl$($base + 1)" 140 "Calc!${cl}${revSrc}")) }

        $rCst = Add-CfRow ($base + 2) $rAttr
        $rCst.Add((New-CellStr "C$($base + 2)" 10 $idxStgCost))
        $rCst.Add((New-CellF "I$($base + 2)" 139 "SUM(K$($base + 2):IP$($base + 2))"))
        $cstSrc = 1810 + $s
        foreach ($cl in $mCols) { $rCst.Add((New-CellF "$cl$($base + 2)" 140 "-Calc!${cl}${cstSrc}")) }

        $rNet = Add-CfRow ($base + 3) $rAttr
        $rNet.Add((New-CellStr "C$($base + 3)" 15 $idxStgNet))
        $rNet.Add((New-CellF "I$($base + 3)" 139 "SUM(K$($base + 3):IP$($base + 3))"))
        foreach ($cl in $mCols) { $rNet.Add((New-CellF "$cl$($base + 3)" 139 "${cl}$($base + 1)+${cl}$($base + 2)")) }

        [void](Add-CfRow ($base + 4) $spAttr)
    }

    # Append Rows 660..961 (On-Demand Dynamic Line View placeholder - ALL hidden, ZERO formulas!)
    $r660 = Add-CfRow 660 @{ ht = "18"; customHeight = "1"; hidden = "1" }
    $r660.Add((New-CellStr "B660" 35 $idxLnHdr))
    for ($ci = 3; $ci -le 9; $ci++) { $r660.Add((New-CellBlank "$(Col-Letter $ci)660" 36)) }

    $r661 = Add-CfRow 661 @{ ht = "16"; customHeight = "1"; hidden = "1" }
    $r661.Add((New-CellStr "B661" 15 $idxLnCat))
    $r661.Add((New-CellStr "C661" 15 $idxLnItem))
    $r661.Add((New-CellStr "I661" 15 $idxLnTot))
    $r661.Add((New-CellStr "J661" 15 $idxLnMeta))

    for ($rn = 662; $rn -le 961; $rn++) {
        $rr = Add-CfRow $rn @{ ht = "15"; customHeight = "1"; hidden = "1" }
        $rr.Add((New-CellBlank "B$rn" 10))
        $rr.Add((New-CellBlank "C$rn" 10))
        $rr.Add((New-CellBlank "I$rn" 139))
        $rr.Add((New-CellBlank "J$rn" 175))
    }

    Sort-WorksheetChildren $cfRoot
    Write-Host "  [8/8] Cashflow: E5 View DV, Rows 405-656 (50 grouped stages), Rows 660-961 (Line placeholder, 0 formulas)"

    # Update sharedStrings counts
    $sstDoc.Root.SetAttributeValue("uniqueCount", [string]$strCount)
    $sstDoc.Root.SetAttributeValue("count", [string]$strCount)

    $patched = @{
        "xl/sharedStrings.xml"       = To-XmlBytes $sstDoc
        "xl/styles.xml"              = To-XmlBytes $stDoc
        "xl/workbook.xml"            = To-XmlBytes $wbDoc
        $sheetPaths["Costs"]         = To-XmlBytes $coDoc
        $sheetPaths["Calc"]          = $calcBytes
        $sheetPaths["Setup"]         = To-XmlBytes $setDoc
        $sheetPaths["Revenue"]       = To-XmlBytes $revDoc
        $sheetPaths["Lots"]          = To-XmlBytes $lotDoc
        $sheetPaths["Standard Fees"] = To-XmlBytes $sfDoc
        $sheetPaths["Critical Path"] = To-XmlBytes $cpDoc
        $sheetPaths["Cashflow"]      = To-XmlBytes $cfDoc
    }
    foreach ($k in $patched.Keys) { Assert-XmlWellFormed $patched[$k] $k }

    if (Test-Path $DstXlsx) { Remove-Item $DstXlsx -Force }
    $fsOut = [System.IO.File]::Create($DstXlsx)
    $zout  = New-Object System.IO.Compression.ZipArchive($fsOut, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($ent in $zin.Entries) {
            $newEnt = $zout.CreateEntry($ent.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
            $outStream = $newEnt.Open()
            if ($patched.ContainsKey($ent.FullName)) {
                $b = $patched[$ent.FullName]
                $outStream.Write($b, 0, $b.Length)
            } else {
                $inStream = $ent.Open()
                $inStream.CopyTo($outStream)
                $inStream.Close()
            }
            $outStream.Close()
        }
    } finally {
        $zout.Dispose()
        $fsOut.Dispose()
    }
    Write-Host "SUCCESS: Built $DstXlsx" -ForegroundColor Green
} finally {
    $zin.Dispose()
    $fsIn.Dispose()
}
