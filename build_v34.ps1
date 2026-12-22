# ==============================================================================
# build_v34.ps1 - Pure-ASCII OOXML Patcher: v33.xlsx -> v34.xlsx
# Upgrades Critical Path to Basic/Detailed + Global/By Year/By Stage Sales Rate
# + Loans QPS Auto Equity Nexus & Manual Lead-In + Bottleneck Visuals.
# Copies all unmodified ZIP entries byte-for-byte. NEVER uses openpyxl.
# ==============================================================================
$ErrorActionPreference = "Stop"

$Root    = "c:\Projects\land-feaso-sidebar"
$SrcXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v33.xlsx"
$DstXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v34.xlsx"

if (-not (Test-Path $SrcXlsx)) { throw "Source template not found: $SrcXlsx" }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$NsM      = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NsR      = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$NsRels   = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/package/2006/relationships"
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
    foreach ($k in $attrs.Keys) {
        $el.SetAttributeValue($k, [string]$attrs[$k])
    }
    if ($null -ne $text) { $el.Value = $text }
    return $el
}

function Ensure-SharedString([System.Xml.Linq.XDocument]$sstDoc, [hashtable]$strMap, [string]$val) {
    if ($strMap.ContainsKey($val)) { return $strMap[$val] }
    $idx = $strMap.Count
    $si = New-Object System.Xml.Linq.XElement($NsM + "si")
    $t = New-Object System.Xml.Linq.XElement($NsM + "t")
    if ($val.StartsWith(" ") -or $val.EndsWith(" ")) {
        $t.SetAttributeValue([System.Xml.Linq.XNamespace]::Xml + "space", "preserve")
    }
    $t.Value = $val
    $si.Add($t)
    $sstDoc.Root.Add($si)
    $strMap[$val] = $idx
    return $idx
}

function New-CellStr([string]$ref, [int]$s, [int]$siIdx) {
    $c = New-Elem "c" @{ r = $ref; s = $s; t = "s" }
    $c.Add((New-Elem "v" @{} ([string]$siIdx)))
    return $c
}

function New-CellNum([string]$ref, [int]$s, [string]$num) {
    $c = New-Elem "c" @{ r = $ref; s = $s }
    $c.Add((New-Elem "v" @{} $num))
    return $c
}

function New-CellF([string]$ref, [int]$s, [string]$formula, [string]$cachedVal = $null, [string]$t = $null) {
    $attrs = @{ r = $ref; s = $s }
    if ($null -ne $t) { $attrs["t"] = $t }
    $c = New-Elem "c" $attrs
    $c.Add((New-Elem "f" @{} $formula))
    if ($null -ne $cachedVal) { $c.Add((New-Elem "v" @{} $cachedVal)) }
    return $c
}

function New-CellBlank([string]$ref, [int]$s) {
    return New-Elem "c" @{ r = $ref; s = $s }
}

function Add-Merge($mcEl, [string]$ref) {
    $mcEl.Add((New-Elem "mergeCell" @{ ref = $ref }))
}

function Add-CfExpr($root, [string]$sqref, [int]$dxfId, [string]$formula, [ref]$prio) {
    $prio.Value++
    $cf = New-Elem "conditionalFormatting" @{ sqref = $sqref }
    $rule = New-Elem "cfRule" @{ type = "expression"; dxfId = $dxfId; priority = $prio.Value }
    $rule.Add((New-Elem "formula" @{} $formula))
    $cf.Add($rule)
    $root.Add($cf)
}

function New-Dv([string]$type, [string]$sqref, [string]$f1, [string]$op = $null, [string]$allowBlank = "1") {
    $attrs = @{ type = $type; allowBlank = $allowBlank; showInputMessage = "1"; showErrorMessage = "1"; sqref = $sqref }
    if ($null -ne $op) { $attrs["operator"] = $op }
    $dv = New-Elem "dataValidation" $attrs
    $dv.Add((New-Elem "formula1" @{} $f1))
    return $dv
}

Write-Host "Opening source template: $SrcXlsx"
$fsIn = [System.IO.File]::Open($SrcXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zin  = New-Object System.IO.Compression.ZipArchive($fsIn, [System.IO.Compression.ZipArchiveMode]::Read)

try {
    # Map sheet names -> zip paths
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
    $i = 0
    foreach ($si in $sstDoc.Root.Elements($NsM + "si")) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($te in $si.Descendants($NsM + "t")) { [void]$sb.Append($te.Value) }
        $s = $sb.ToString()
        if (-not $strMap.ContainsKey($s)) { $strMap[$s] = $i }
        $i++
    }
    # Use sequential index based on actual count of <si> elements
    $strCount = @($sstDoc.Root.Elements($NsM + "si")).Count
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

    $idxV34 = Add-S "v34"
    Write-Host "  [1/5] sharedStrings.xml loaded (initial=$i, v34=$idxV34)"

    # 2. styles.xml (append 3 badge dxfs + 2 cellXfs: centered 0% calc, unlocked General num input)
    $stDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/styles.xml"))
    $dxfs = $stDoc.Root.Element($NsM + "dxfs")
    $dxfBaseCount = @($dxfs.Elements($NsM + "dxf")).Count
    if ($dxfBaseCount -ne 81) { throw "Expected 81 dxfs in v33 styles.xml, got $dxfBaseCount" }

    function Append-BadgeDxf([string]$fgRgb, [string]$bgRgb) {
        $d = New-Elem "dxf"
        $f = New-Elem "font"
        $f.Add((New-Elem "b"))
        $f.Add((New-Elem "color" @{ rgb = $fgRgb }))
        $fl = New-Elem "fill"
        $pf = New-Elem "patternFill" @{ patternType = "solid" }
        $pf.Add((New-Elem "bgColor" @{ rgb = $bgRgb }))
        $fl.Add($pf)
        $d.Add($f)
        $d.Add($fl)
        $dxfs.Add($d)
    }
    Append-BadgeDxf "FF9A3412" "FFFFEDD5"  # 81: DA-Gated (orange)
    Append-BadgeDxf "FF92400E" "FFFEF3C7"  # 82: QPS-Gated (amber)
    Append-BadgeDxf "FF1E40AF" "FFDBEAFE"  # 83: Construction-Led (blue)
    $dxfs.SetAttributeValue("count", [string](@($dxfs.Elements($NsM + "dxf")).Count))

    $cellXfs = $stDoc.Root.Element($NsM + "cellXfs")
    $xfBaseCount = @($cellXfs.Elements($NsM + "xf")).Count
    # xf[xfBaseCount] = centered 0% white calc cell (for Delivery %)
    $xfPctCalc = New-Elem "xf" @{ numFmtId = "9"; fontId = "3"; fillId = "0"; borderId = "0"; xfId = "0"; applyNumberFormat = "1"; applyFont = "1"; applyAlignment = "1" }
    $xfPctCalc.Add((New-Elem "alignment" @{ horizontal = "center"; vertical = "center" }))
    $cellXfs.Add($xfPctCalc)
    $sPctCalc = $xfBaseCount

    # xf[xfBaseCount+1] = unlocked General centered cream input (for Sales Rate decimal inputs)
    $xfDecIn = New-Elem "xf" @{ numFmtId = "0"; fontId = "6"; fillId = "4"; borderId = "1"; xfId = "0"; applyNumberFormat = "1"; applyFont = "1"; applyFill = "1"; applyBorder = "1"; applyAlignment = "1"; applyProtection = "1" }
    $xfDecIn.Add((New-Elem "alignment" @{ horizontal = "center"; vertical = "center" }))
    $xfDecIn.Add((New-Elem "protection" @{ locked = "0" }))
    $cellXfs.Add($xfDecIn)
    $sDecIn = $xfBaseCount + 1

    # xf[xfBaseCount+2] = centered bold badge base cell
    $xfBadge = New-Elem "xf" @{ numFmtId = "0"; fontId = "3"; fillId = "0"; borderId = "0"; xfId = "0"; applyFont = "1"; applyAlignment = "1" }
    $xfBadge.Add((New-Elem "alignment" @{ horizontal = "center"; vertical = "center" }))
    $cellXfs.Add($xfBadge)
    $sBadge = $xfBaseCount + 2

    # xf[xfBaseCount+3] = right-aligned/centered summary card value with right border
    $xfSumVal = New-Elem "xf" @{ numFmtId = "0"; fontId = "2"; fillId = "0"; borderId = "39"; xfId = "0"; applyFont = "1"; applyBorder = "1"; applyAlignment = "1" }
    $xfSumVal.Add((New-Elem "alignment" @{ horizontal = "center"; vertical = "center" }))
    $cellXfs.Add($xfSumVal)
    $sSumVal = $xfBaseCount + 3

    # xf[xfBaseCount+4] = summary card bottom value with right+bottom border
    $xfSumValBot = New-Elem "xf" @{ numFmtId = "0"; fontId = "2"; fillId = "0"; borderId = "36"; xfId = "0"; applyFont = "1"; applyBorder = "1"; applyAlignment = "1" }
    $xfSumValBot.Add((New-Elem "alignment" @{ horizontal = "center"; vertical = "center" }))
    $cellXfs.Add($xfSumValBot)
    $sSumValBot = $xfBaseCount + 4

    $cellXfs.SetAttributeValue("count", [string](@($cellXfs.Elements($NsM + "xf")).Count))
    Write-Host "  [2/5] styles.xml: dxfs=$($dxfs.Attribute('count').Value) cellXfs=$($cellXfs.Attribute('count').Value)"

    # 3. Costs!V1 -> v34
    $coDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $coV1 = $coDoc.Root.Element($NsM + "sheetData").Descendants($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "V1" } | Select-Object -First 1
    if ($null -eq $coV1) { throw "Costs!V1 not found" }
    $coV1.SetAttributeValue("t", "s")
    $vEl = $coV1.Element($NsM + "v")
    if ($null -eq $vEl) { $vEl = New-Elem "v"; $coV1.Add($vEl) }
    $vEl.Value = [string]$idxV34
    Write-Host "  [3/5] Costs!V1 updated to 'v34'"

    # 4. workbook.xml defined names
    $dnsEl = $wbDoc.Root.Element($NsM + "definedNames")
    $dnUpdates = @{
        "Prog_PreSale"   = "'Critical Path'!`$F`$40:`$F`$89"
        "Prog_ProfStart" = "'Critical Path'!`$I`$40:`$I`$89"
        "Prog_CivStart"  = "'Critical Path'!`$K`$40:`$K`$89"
        "Prog_Settle"    = "'Critical Path'!`$M`$40:`$M`$89"
        "Prog_ProfSpan"  = "'Critical Path'!`$N`$40:`$N`$89"
        "Prog_CivSpan"   = "'Critical Path'!`$O`$40:`$O`$89"
        "Prog_StatM"     = "'Critical Path'!`$P`$40:`$P`$89"
        "Prog_Ovr"       = "'Critical Path'!`$F`$27:`$BC`$35"
        "Hide_Prog"      = "'Critical Path'!`$IL`$1:`$IL`$96"
        "Prog_Mode"      = "'Critical Path'!`$G`$17"
        "Prog_SalesMode" = "'Critical Path'!`$K`$6"
        "Prog_QPSLink"   = "'Critical Path'!`$G`$15"
        "Prog_QPSMode"   = "'Critical Path'!`$K`$15"
        "Prog_QPSLead"   = "'Critical Path'!`$G`$16"
        "Prog_SalesYr"   = "'Critical Path'!`$F`$23:`$Y`$23"
        "Prog_StgRate"   = "'Critical Path'!`$F`$27:`$BC`$27"
        "Prog_CumSales"  = "'Critical Path'!`$F`$102:`$IK`$102"
    }
    foreach ($name in $dnUpdates.Keys) {
        $existing = $dnsEl.Elements($NsM + "definedName") | Where-Object { $_.Attribute("name").Value -eq $name } | Select-Object -First 1
        if ($null -ne $existing) {
            $existing.Value = $dnUpdates[$name]
        } else {
            $dnsEl.Add((New-Elem "definedName" @{ name = $name } $dnUpdates[$name]))
        }
    }
    Write-Host "  [4/5] workbook.xml: updated/added $($dnUpdates.Count) Prog_* / Hide_Prog defined names"

    # 5. Rebuild Critical Path sheet cleanly (strict CT_Worksheet order, NO objects="1")
    $cpDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Critical Path"]))
    $cpRoot = $cpDoc.Root

    # Update dimension
    $cpRoot.Element($NsM + "dimension").SetAttributeValue("ref", "A1:IK154")

    # Rebuild cols (NEVER hide B:U = cols 2..21, except col 4 Active helper!)
    $colsEl = $cpRoot.Element($NsM + "cols")
    $colsEl.RemoveNodes()
    $colsEl.Add((New-Elem "col" @{ min = "1";  max = "1";  width = "2";  customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "2";  max = "2";  width = "8";  customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "3";  max = "3";  width = "26"; customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "4";  max = "4";  width = "8";  customWidth = "1"; hidden = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "5";  max = "5";  width = "9";  customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "6";  max = "16"; width = "11.5"; customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "17"; max = "19"; width = "10"; customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "20"; max = "20"; width = "10"; customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "21"; max = "21"; width = "16.5"; customWidth = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "22"; max = "55"; width = "11.5"; customWidth = "1"; hidden = "1" }))
    $colsEl.Add((New-Elem "col" @{ min = "56"; max = "246"; width = "9"; customWidth = "1"; hidden = "1" }))

    # Rebuild sheetData
    $sd = $cpRoot.Element($NsM + "sheetData")
    $sd.RemoveNodes()

    # Rebuild mergeCells
    $mc = $cpRoot.Element($NsM + "mergeCells")
    if ($null -eq $mc) { $mc = New-Elem "mergeCells"; $cpRoot.Add($mc) }
    $mc.RemoveNodes()

    # Helper to append a row
    function Add-Row([int]$rn, [hashtable]$attrs = @{}) {
        $attrs["r"] = [string]$rn
        $r = New-Elem "row" $attrs
        $sd.Add($r)
        return $r
    }

    # --- Row 1 & 2: Title & Subtitle ---
    $r1 = Add-Row 1 @{ ht = "24"; customHeight = "1" }
    $r1.Add((New-CellBlank "A1" 360))
    $r1.Add((New-CellStr "B1" 31 (Add-S "CRITICAL PATH")))
    for ($c = 3; $c -le 21; $c++) { $r1.Add((New-CellBlank "$(Col-Letter $c)1" 31)) }
    $r1.Add((New-CellStr "IL1" 315 (Add-S "Show")))

    $r2 = Add-Row 2 @{ ht = "30"; customHeight = "1" }
    $r2.Add((New-CellBlank "A2" 360))
    $r2.Add((New-CellStr "B2" 334 (Add-S "Drives stage timing on Costs (Start / Span) and Revenue (Pre-sale / Settlement). Switch Basic / Detailed or Sales Rate Mode (Global / By Year / By Stage) via the dropdowns below or the xFEASO sidebar.")))
    for ($c = 3; $c -le 21; $c++) { $r2.Add((New-CellBlank "$(Col-Letter $c)2" 315)) }
    $r2.Add((New-CellStr "IL2" 315 (Add-S "Show")))
    Add-Merge $mc "B2:U2"

    # Row 3 spacer
    $r3 = Add-Row 3 @{ ht = "8"; customHeight = "1" }
    $r3.Add((New-CellStr "IL3" 315 (Add-S "Show")))

    # --- Row 4: Section Headers for Assumptions (B4:L4) & Summary (N4:U4) ---
    $r4 = Add-Row 4 @{ ht = "18"; customHeight = "1" }
    $r4.Add((New-CellBlank "A4" 360))
    $r4.Add((New-CellStr "B4" 504 (Add-S "ASSUMPTIONS")))
    for ($c = 3; $c -le 6; $c++) { $r4.Add((New-CellBlank "$(Col-Letter $c)4" 505)) }
    $r4.Add((New-CellStr "G4" 505 (Add-S "Global")))
    $r4.Add((New-CellStr "H4" 505 (Add-S "Notes / Mode")))
    for ($c = 9; $c -le 11; $c++) { $r4.Add((New-CellBlank "$(Col-Letter $c)4" 505)) }
    $r4.Add((New-CellBlank "L4" 506))
    $r4.Add((New-CellStr "N4" 504 (Add-S "PROGRAMME & BOTTLENECK SUMMARY")))
    for ($c = 15; $c -le 20; $c++) { $r4.Add((New-CellBlank "$(Col-Letter $c)4" 505)) }
    $r4.Add((New-CellBlank "U4" 506))
    $r4.Add((New-CellStr "IL4" 315 (Add-S "Show")))
    Add-Merge $mc "B4:F4"
    Add-Merge $mc "H4:L4"
    Add-Merge $mc "N4:U4"

    # Left Assumptions data rows 5..18 + Right Summary rows 5..18
    $sumRows = @(
        @{ rn = 5;  lbl = "Active Stages / Total Lots";         f = 'In_NStages&" stg  |  "&TEXT(SUM(E40:E89),"#,##0")&" lots"'; t = "str" },
        @{ rn = 6;  lbl = "Binding (Last) Stage";               f = 'IF(COUNT(M40:M89)=0,"-",IFERROR(INDEX(C40:C89,MATCH(MAX(M40:M89),M40:M89,0)),"-"))'; t = "str" },
        @{ rn = 7;  lbl = "Final Settlement";                   f = 'IF(G18="","-","M"&G18&" ("&TEXT(EDATE(In_Start,G18-1),"mmm-yy")&")")'; t = "str" },
        @{ rn = 8;  lbl = "Primary Bottleneck";                 f = 'IF(COUNT(M40:M89)=0,"-",IFERROR(INDEX(U40:U89,MATCH(MAX(M40:M89),M40:M89,0)),"-"))'; t = "str" },
        @{ rn = 9;  lbl = "Stage Drivers (S / Q / C / D)";      f = '"S:"&COUNTIF(U40:U89,"Sales-Led")&"  Q:"&COUNTIF(U40:U89,"QPS-Gated")&"  C:"&COUNTIF(U40:U89,"Construction-Led")&"  D:"&COUNTIF(U40:U89,"DA-Gated")'; t = "str" },
        @{ rn = 10; lbl = "Avg Pre-Sale to Settle Cycle";       f = 'IF(COUNTIF(D40:D89,"Y")=0,"-",TEXT(SUMPRODUCT((D40:D89="Y")*(N(M40:M89)-N(F40:F89)))/MAX(1,COUNTIF(D40:D89,"Y")),"0.0")&" mths")'; t = "str" },
        @{ rn = 11; lbl = "Avg Delivery Share (Civil+Title)";   f = 'IF(COUNTIF(D40:D89,"Y")=0,"-",TEXT(SUMPRODUCT((D40:D89="Y")*N(T40:T89))/MAX(1,COUNTIF(D40:D89,"Y")),"0%"))'; t = "str" },
        @{ rn = 12; lbl = "Timeline (Open | Sales | Deliv)";    f = 'IF(G18="","-",Prog_PS&"m | "&MAX(0,IFERROR(INDEX(K40:K89,MATCH(MAX(M40:M89),M40:M89,0)),0)-Prog_PS)&"m | "&MAX(0,G18-IFERROR(INDEX(K40:K89,MATCH(MAX(M40:M89),M40:M89,0)),0))&"m")'; t = "str" },
        @{ rn = 13; lbl = "Sensitivity: +2 lots/mth sales";     f = 'IF(OR(SUM(E40:E89)=0,Prog_Rate<=0),"-","~"&ROUND(MAX(0,SUM(E40:E89)/Prog_Rate-SUM(E40:E89)/(Prog_Rate+2)),0)&" mths faster")'; t = "str" },
        @{ rn = 14; lbl = "Sensitivity: -1m construction";      f = 'IF(G18="","-","1 mth faster (last stage)")'; t = "str" },
        @{ rn = 15; lbl = "QPS Civil Link Status";              f = 'IF(G15="Y",COUNTIF(E105:E154,">0")&" loan(s) ("&K15&")","Off (% pre-sold)")'; t = "str" },
        @{ rn = 16; lbl = "Exact Sidebar QPS Align";            f = 'IF(G15<>"Y","-",IF(COUNT(M105:M154)>0,"Aligned ("&COUNT(M105:M154)&" stg)","Live Formula"))'; t = "str" }
    )
    $sumMap = @{}
    foreach ($sr in $sumRows) { $sumMap[$sr.rn] = $sr }

    for ($rn = 5; $rn -le 18; $rn++) {
        $row = Add-Row $rn @{ ht = "16"; customHeight = "1" }
        $row.Add((New-CellBlank "A$rn" 360))
        $lblS = if ($rn -eq 18) { 511 } else { 507 }
        $midS = if ($rn -eq 18) { 472 } else { 315 }
        $endS = if ($rn -eq 18) { 588 } else { 586 }

        switch ($rn) {
            5 {
                $row.Add((New-CellStr "B5" $lblS (Add-S "Pre-sale commencement month")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)5" $midS)) }
                $row.Add((New-CellNum "G5" 41 "16"))
                $row.Add((New-CellF "H5" 584 'IF(N(G5)=0,"",TEXT(EDATE(In_Start,G5-1),"mmm-yy"))' $null "str"))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)5" $midS)) }
                $row.Add((New-CellBlank "L5" $endS))
                Add-Merge $mc "H5:L5"
            }
            6 {
                $row.Add((New-CellStr "B6" $lblS (Add-S "Sales rate per month (lots)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)6" $midS)) }
                $row.Add((New-CellNum "G6" $sDecIn "10"))
                $row.Add((New-CellStr "H6" 585 (Add-S "Sales Rate Mode:")))
                $row.Add((New-CellBlank "I6" 315))
                $row.Add((New-CellBlank "J6" 315))
                $row.Add((New-CellStr "K6" 41 (Add-S "Global")))
                $row.Add((New-CellBlank "L6" $endS))
                Add-Merge $mc "H6:J6"
                Add-Merge $mc "K6:L6"
            }
            7 {
                $row.Add((New-CellStr "B7" $lblS (Add-S "Pre-sale % prior to civil (fallback if no QPS)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)7" $midS)) }
                $row.Add((New-CellNum "G7" 157 "0.4"))
                $row.Add((New-CellStr "H7" 585 (Add-S "(used when QPS link Off or no stage loan)")))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)7" $midS)) }
                $row.Add((New-CellBlank "L7" $endS))
                Add-Merge $mc "H7:L7"
            }
            8 {
                $row.Add((New-CellStr "B8" $lblS (Add-S "Average construction timeframe per stage (months)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)8" $midS)) }
                $row.Add((New-CellNum "G8" 41 "8"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)8" $midS)) }
                $row.Add((New-CellBlank "L8" $endS))
            }
            9 {
                $row.Add((New-CellStr "B9" $lblS (Add-S "Average timeframe to achieve DA / Planning Permit (months)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)9" $midS)) }
                $row.Add((New-CellNum "G9" 41 "6"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)9" $midS)) }
                $row.Add((New-CellBlank "L9" $endS))
            }
            10 {
                $row.Add((New-CellStr "B10" $lblS (Add-S "Average timeframe between civil completion and settlements (months)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)10" $midS)) }
                $row.Add((New-CellNum "G10" 41 "1"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)10" $midS)) }
                $row.Add((New-CellBlank "L10" $endS))
            }
            11 {
                $row.Add((New-CellStr "B11" $lblS (Add-S "Pre-sale to settlement duration (months)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)11" $midS)) }
                $row.Add((New-CellF "G11" 159 'IF(N(M40)=0,"",M40-F40)'))
                $row.Add((New-CellStr "H11" 585 (Add-S "(Stage 1: first pre-sale to first settlement)")))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)11" $midS)) }
                $row.Add((New-CellBlank "L11" $endS))
                Add-Merge $mc "H11:L11"
            }
            12 {
                $row.Add((New-CellStr "B12" $lblS (Add-S "Professional Fees incurred prior to civil commencement (%)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)12" $midS)) }
                $row.Add((New-CellNum "G12" 157 "0.6"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)12" $midS)) }
                $row.Add((New-CellBlank "L12" $endS))
            }
            13 {
                $row.Add((New-CellStr "B13" $lblS (Add-S "Months prior to settlements that statutory fees are incurred")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)13" $midS)) }
                $row.Add((New-CellNum "G13" 41 "2"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)13" $midS)) }
                $row.Add((New-CellBlank "L13" $endS))
            }
            14 {
                $row.Add((New-CellStr "B14" $lblS (Add-S "Minimum months between DA approval and civil commencement")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)14" $midS)) }
                $row.Add((New-CellNum "G14" 41 "3"))
                for ($c = 8; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)14" $midS)) }
                $row.Add((New-CellBlank "L14" $endS))
            }
            15 {
                $row.Add((New-CellStr "B15" $lblS (Add-S "Link civil commencement to Loans QPS? (Y/N)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)15" $midS)) }
                $row.Add((New-CellStr "G15" 41 (Add-S "N")))
                $row.Add((New-CellStr "H15" 585 (Add-S "QPS Lead-In Mode:")))
                $row.Add((New-CellBlank "I15" 315))
                $row.Add((New-CellBlank "J15" 315))
                $row.Add((New-CellStr "K15" 41 (Add-S "Auto")))
                $row.Add((New-CellBlank "L15" $endS))
                Add-Merge $mc "H15:J15"
                Add-Merge $mc "K15:L15"
            }
            16 {
                $row.Add((New-CellStr "B16" $lblS (Add-S "Civil lead-in prior to QPS (months)")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)16" $midS)) }
                $row.Add((New-CellNum "G16" 41 "0"))
                $row.Add((New-CellF "H16" 585 'IF(G15<>"Y","(inactive - QPS link is Off)",IF(K15="Auto","(Auto Equity Nexus active; Manual ignored)","(months prior to QPS to start civils)"))' $null "str"))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)16" $midS)) }
                $row.Add((New-CellBlank "L16" $endS))
                Add-Merge $mc "H16:L16"
            }
            17 {
                $row.Add((New-CellStr "B17" $lblS (Add-S "Critical Path Mode")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)17" $midS)) }
                $row.Add((New-CellStr "G17" 41 (Add-S "Basic")))
                $row.Add((New-CellF "H17" 585 'IF(G17="Detailed","Detailed: stage columns active below","Basic: global assumptions apply to all stages")' $null "str"))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)17" $midS)) }
                $row.Add((New-CellBlank "L17" $endS))
                Add-Merge $mc "H17:L17"
            }
            18 {
                $row.Add((New-CellStr "B18" $lblS (Add-S "Last stage settles in month")))
                for ($c = 3; $c -le 6; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)18" $midS)) }
                $row.Add((New-CellF "G18" 512 'IF(COUNT(M40:M89)=0,"",MAX(M40:M89))'))
                $row.Add((New-CellF "H18" 587 'IF(G18="","",TEXT(EDATE(In_Start,G18-1),"mmm-yy")&IF(G18>In_Horizon,"  ! beyond model horizon",""))' $null "str"))
                for ($c = 9; $c -le 11; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)18" $midS)) }
                $row.Add((New-CellBlank "L18" $endS))
                Add-Merge $mc "H18:L18"
            }
        }
        Add-Merge $mc "B${rn}:F${rn}"

        # Right-hand Summary Card (N:U)
        if ($sumMap.ContainsKey($rn)) {
            $sr = $sumMap[$rn]
            $row.Add((New-CellStr "N$rn" 507 (Add-S $sr.lbl)))
            for ($c = 15; $c -le 18; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)$rn" 315)) }
            $row.Add((New-CellF "S$rn" $sSumVal $sr.f $null $sr.t))
            $row.Add((New-CellBlank "T$rn" 315))
            $row.Add((New-CellBlank "U$rn" 586))
            Add-Merge $mc "N${rn}:R${rn}"
            Add-Merge $mc "S${rn}:U${rn}"
        } elseif ($rn -eq 17) {
            $row.Add((New-CellStr "N17" 507 (Add-S "Use Critical Path sidebar to switch modes,")))
            for ($c = 15; $c -le 20; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)17" 315)) }
            $row.Add((New-CellBlank "U17" 586))
            Add-Merge $mc "N17:U17"
        } elseif ($rn -eq 18) {
            $row.Add((New-CellStr "N18" 511 (Add-S "align exact QPS nexus, or link Costs & Revenue.")))
            for ($c = 15; $c -le 20; $c++) { $row.Add((New-CellBlank "$(Col-Letter $c)18" 472)) }
            $row.Add((New-CellBlank "U18" 588))
            Add-Merge $mc "N18:U18"
        }

        $row.Add((New-CellStr "IL$rn" 315 (Add-S "Show")))
    }

    # Row 19 spacer
    $r19 = Add-Row 19 @{ ht = "8"; customHeight = "1" }
    $r19.Add((New-CellStr "IL19" 315 (Add-S "Show")))

    # --- Rows 20..23: Sales Rate by Year Table (hidden by default when K6="Global") ---
    $r20 = Add-Row 20 @{ ht = "16"; customHeight = "1"; hidden = "1" }
    $r20.Add((New-CellBlank "A20" 360))
    $r20.Add((New-CellStr "B20" 35 (Add-S "SALES RATE BY YEAR  (lots/month - mint = linked to Global; overtype any year for market cycles)")))
    for ($c = 3; $c -le 25; $c++) { $r20.Add((New-CellBlank "$(Col-Letter $c)20" 35)) }
    $r20.Add((New-CellF "IL20" 315 'IF(Prog_SalesMode="By Year","Show","Hide")' "Hide" "str"))

    $r21 = Add-Row 21 @{ ht = "18"; customHeight = "1"; hidden = "1" }
    $r21.Add((New-CellBlank "A21" 360))
    $r21.Add((New-CellStr "B21" 496 (Add-S "Project Year")))
    for ($c = 3; $c -le 5; $c++) { $r21.Add((New-CellBlank "$(Col-Letter $c)21" 462)) }
    Add-Merge $mc "B21:E21"
    for ($y = 1; $y -le 20; $y++) {
        $col = Col-Letter (5 + $y)
        $r21.Add((New-CellStr "${col}21" 462 (Add-S "Yr $y")))
    }
    $r21.Add((New-CellF "IL21" 315 'IF(Prog_SalesMode="By Year","Show","Hide")' "Hide" "str"))

    $r22 = Add-Row 22 @{ ht = "15"; customHeight = "1"; hidden = "1" }
    $r22.Add((New-CellBlank "A22" 360))
    $r22.Add((New-CellStr "B22" 497 (Add-S "Calendar Year")))
    for ($c = 3; $c -le 5; $c++) { $r22.Add((New-CellBlank "$(Col-Letter $c)22" 47)) }
    Add-Merge $mc "B22:E22"
    for ($y = 1; $y -le 20; $y++) {
        $col = Col-Letter (5 + $y)
        $r22.Add((New-CellF "${col}22" 47 "YEAR(EDATE(In_Start,$($y - 1)*12))"))
    }
    $r22.Add((New-CellF "IL22" 315 'IF(Prog_SalesMode="By Year","Show","Hide")' "Hide" "str"))

    $r23 = Add-Row 23 @{ ht = "17"; customHeight = "1"; hidden = "1" }
    $r23.Add((New-CellBlank "A23" 360))
    $r23.Add((New-CellStr "B23" 497 (Add-S "Avg Sales Rate (lots/mth)")))
    for ($c = 3; $c -le 5; $c++) { $r23.Add((New-CellBlank "$(Col-Letter $c)23" 10)) }
    Add-Merge $mc "B23:E23"
    for ($y = 1; $y -le 20; $y++) {
        $col = Col-Letter (5 + $y)
        $r23.Add((New-CellF "${col}23" $sDecIn "Prog_Rate" "10"))
    }
    $r23.Add((New-CellF "IL23" 315 'IF(Prog_SalesMode="By Year","Show","Hide")' "Hide" "str"))

    # Row 24 spacer
    $r24 = Add-Row 24 @{ ht = "8"; customHeight = "1" }
    $r24.Add((New-CellStr "IL24" 315 (Add-S "Show")))

    # --- Rows 25..36: Detailed Stage Assumptions Matrix (hidden by default when G17="Basic") ---
    $r25 = Add-Row 25 @{ ht = "16"; customHeight = "1"; hidden = "1" }
    $r25.Add((New-CellBlank "A25" 360))
    $r25.Add((New-CellStr "B25" 35 (Add-S "DETAILED STAGE ASSUMPTIONS  (stages across columns - mint = linked to Global; overtype any stage cell)")))
    for ($c = 3; $c -le 21; $c++) { $r25.Add((New-CellBlank "$(Col-Letter $c)25" 35)) }
    $r25.Add((New-CellF "IL25" 315 'IF(Prog_Mode="Detailed","Show","Hide")' "Hide" "str"))

    $r26 = Add-Row 26 @{ ht = "24"; customHeight = "1"; hidden = "1" }
    $r26.Add((New-CellBlank "A26" 360))
    $r26.Add((New-CellStr "B26" 496 (Add-S "Assumption (by Stage)")))
    for ($c = 3; $c -le 5; $c++) { $r26.Add((New-CellBlank "$(Col-Letter $c)26" 462)) }
    Add-Merge $mc "B26:E26"
    for ($s = 1; $s -le 50; $s++) {
        $col = Col-Letter (5 + $s)
        $r26.Add((New-CellF "${col}26" 462 "IF($s<=In_NStages,INDEX(StgName,$s),`"`")" $null "str"))
    }
    $r26.Add((New-CellF "IL26" 315 'IF(Prog_Mode="Detailed","Show","Hide")' "Hide" "str"))

    $matRows = @(
        @{ rn = 27; lbl = "Sales rate (lots/mth)";                        f = "Prog_Rate";    st = $sDecIn },
        @{ rn = 28; lbl = "% pre-sold prior to civil (fallback)";         f = "Prog_Pct";     st = 157 },
        @{ rn = 29; lbl = "DA / Planning timeframe (months)";             f = "Prog_DA";      st = 41 },
        @{ rn = 30; lbl = "Min gap: DA approval to civil start (months)"; f = "Prog_Buf";     st = 41 },
        @{ rn = 31; lbl = "Construction timeframe (months)";              f = "Prog_CT";      st = 41 },
        @{ rn = 32; lbl = "Civil completion to settlements (months)";     f = "Prog_CS";      st = 41 },
        @{ rn = 33; lbl = "Prof. fees incurred prior to civil (%)";       f = "Prog_PF";      st = 157 },
        @{ rn = 34; lbl = "Stat. fees months prior to settle";            f = "Prog_SF";      st = 41 },
        @{ rn = 35; lbl = "Civil lead-in prior to QPS (months, Manual)";  f = "Prog_QPSLead"; st = 41 }
    )
    foreach ($mr in $matRows) {
        $rn = $mr.rn
        $rr = Add-Row $rn @{ ht = "16"; customHeight = "1"; hidden = "1" }
        $rr.Add((New-CellBlank "A$rn" 360))
        $rr.Add((New-CellStr "B$rn" 497 (Add-S $mr.lbl)))
        for ($c = 3; $c -le 5; $c++) { $rr.Add((New-CellBlank "$(Col-Letter $c)$rn" 10)) }
        Add-Merge $mc "B${rn}:E${rn}"
        for ($s = 1; $s -le 50; $s++) {
            $col = Col-Letter (5 + $s)
            $rr.Add((New-CellF "${col}$rn" $mr.st $mr.f))
        }
        $rr.Add((New-CellF "IL$rn" 315 'IF(Prog_Mode="Detailed","Show","Hide")' "Hide" "str"))
    }
    $r36 = Add-Row 36 @{ ht = "8"; customHeight = "1"; hidden = "1" }
    $r36.Add((New-CellF "IL36" 315 'IF(Prog_Mode="Detailed","Show","Hide")' "Hide" "str"))

    # Row 37 spacer
    $r37 = Add-Row 37 @{ ht = "6"; customHeight = "1" }
    $r37.Add((New-CellStr "IL37" 315 (Add-S "Show")))

    # --- Rows 38..89: Stage Critical Path Output Schedule ---
    $r38 = Add-Row 38 @{ ht = "16"; customHeight = "1" }
    $r38.Add((New-CellBlank "A38" 360))
    $r38.Add((New-CellStr "B38" 35 (Add-S "STAGE CRITICAL PATH SCHEDULE  (calculated milestones & binding driver; months from Setup project start)")))
    for ($c = 3; $c -le 21; $c++) { $r38.Add((New-CellBlank "$(Col-Letter $c)38" 35)) }
    $r38.Add((New-CellStr "IL38" 315 (Add-S "Show")))

    $r39 = Add-Row 39 @{ ht = "38"; customHeight = "1" }
    $r39.Add((New-CellBlank "A39" 360))
    $hdrs = @(
        "Stage #", "Stage Name", "Active", "Lots",
        "Pre-sale start", "Sales / QPS target", "QPS lead-in (m)",
        "DA lodged / prof. start", "DA approved", "Civil start",
        "Civil completion", "Settle start", "Prof. span (m)",
        "Civil span (m)", "Stat. fees mth",
        "Pre-sale date", "Civil start date", "Settle date",
        "Delivery %", "Critical Driver"
    )
    for ($h = 0; $h -lt $hdrs.Count; $h++) {
        $col = Col-Letter (2 + $h)
        $hs = if ($h -eq 0) { 496 } elseif ($h -eq ($hdrs.Count - 1)) { 465 } else { 462 }
        $r39.Add((New-CellStr "${col}39" $hs (Add-S $hdrs[$h])))
    }
    $r39.Add((New-CellStr "IL39" 315 (Add-S "Show")))

    for ($s = 1; $s -le 50; $s++) {
        $sr = 39 + $s
        $hr = 104 + $s
        $sc = Col-Letter (5 + $s)
        $attrs = @{ ht = "16"; customHeight = "1" }
        if ($s -gt 10) { $attrs["hidden"] = "1" }
        $row = Add-Row $sr $attrs
        $row.Add((New-CellBlank "A$sr" 360))

        $detRate = "IF(Prog_Mode=`"Detailed`",N(${sc}`$27),Prog_Rate)"
        $detPct  = "IF(Prog_Mode=`"Detailed`",N(${sc}`$28),Prog_Pct)"
        $detDA   = "IF(Prog_Mode=`"Detailed`",N(${sc}`$29),Prog_DA)"
        $detBuf  = "IF(Prog_Mode=`"Detailed`",N(${sc}`$30),Prog_Buf)"
        $detCT   = "IF(Prog_Mode=`"Detailed`",N(${sc}`$31),Prog_CT)"
        $detCS   = "IF(Prog_Mode=`"Detailed`",N(${sc}`$32),Prog_CS)"
        $detPF   = "IF(Prog_Mode=`"Detailed`",N(${sc}`$33),Prog_PF)"
        $detSF   = "IF(Prog_Mode=`"Detailed`",N(${sc}`$34),Prog_SF)"
        $detLead = "IF(Prog_Mode=`"Detailed`",N(${sc}`$35),Prog_QPSLead)"

        $psByYr  = "IF(B${hr}<=0,Prog_PS,IF(B${hr}<=`$F`$102,1,IF(B${hr}>MAX(`$F`$102:`$IK`$102),240,IFERROR(MATCH(B${hr}-0.0001,`$F`$102:`$IK`$102,1)+1,240))))"
        $tgtLots = "B${hr}+${detPct}*E${sr}"
        $tgtByYr = "IF(${tgtLots}<=0,F${sr},IF(${tgtLots}<=`$F`$102,1,IF(${tgtLots}>MAX(`$F`$102:`$IK`$102),240,IFERROR(MATCH(${tgtLots}-0.0001,`$F`$102:`$IK`$102,1)+1,240))))"
        $sellOut = "IF(D${hr}>0,ROUNDUP(N(E${sr})/D${hr},0),999)"
        $delivM  = "(O${sr}+${detCS})"

        $row.Add((New-CellNum "B$sr" 497 "$s"))
        $row.Add((New-CellF "C$sr" 10  "INDEX(StgName,B$sr)" $null "str"))
        $row.Add((New-CellF "D$sr" 47  "IF(B$sr<=In_NStages,`"Y`",`"-`")" $null "str"))
        $row.Add((New-CellF "E$sr" 158 "IF(D$sr=`"Y`",N(Revenue!E$(6 + $s)),`"`")"))
        $row.Add((New-CellF "F$sr" 156 "IF(`$D$sr<>`"Y`",`"`",IF(Prog_SalesMode=`"By Year`",$psByYr,IF(Prog_SalesMode=`"By Stage`",Prog_PS+ROUNDUP(C${hr},0),Prog_PS+IF(Prog_Rate>0,ROUNDUP(B${hr}/Prog_Rate,0),0))))"))
        $row.Add((New-CellF "G$sr" 156 "IF(`$D$sr<>`"Y`",`"`",IF(AND(Prog_QPSLink=`"Y`",K${hr}>0),K${hr},IF(Prog_SalesMode=`"By Year`",$tgtByYr,F$sr+IF(D${hr}>0,ROUNDUP(${detPct}*E$sr/D${hr},0),0))))"))
        $row.Add((New-CellF "H$sr" 156 "IF(`$D$sr<>`"Y`",`"`",IF(OR(Prog_QPSLink<>`"Y`",K${hr}<=0),0,IF(Prog_QPSMode=`"Manual`",MAX(0,$detLead),IF(ISNUMBER(M${hr}),MAX(0,M${hr}),L${hr}))))"))
        $row.Add((New-CellF "I$sr" 156 "IF(`$D$sr<>`"Y`",`"`",MAX(1,K$sr-$detBuf-$detDA))"))
        $row.Add((New-CellF "J$sr" 156 "IF(`$D$sr<>`"Y`",`"`",MAX(1,K$sr-$detBuf))"))
        $row.Add((New-CellF "K$sr" 159 "IF(`$D$sr<>`"Y`",`"`",MAX(1,MAX(G$sr-H$sr,1+$detDA+$detBuf)))"))
        $row.Add((New-CellF "L$sr" 156 "IF(`$D$sr<>`"Y`",`"`",K$sr+O$sr-1)"))
        $row.Add((New-CellF "M$sr" 159 "IF(`$D$sr<>`"Y`",`"`",L$sr+$detCS)"))
        $row.Add((New-CellF "N$sr" 156 "IF(`$D$sr<>`"Y`",`"`",MAX(1,ROUND(MAX(1,K$sr-I$sr)/MAX(0.01,$detPF),0)))"))
        $row.Add((New-CellF "O$sr" 156 "IF(`$D$sr<>`"Y`",`"`",MAX(1,$detCT))"))
        $row.Add((New-CellF "P$sr" 156 "IF(`$D$sr<>`"Y`",`"`",MAX(1,M$sr-$detSF))"))
        $row.Add((New-CellF "Q$sr" 47  "IF(F$sr=`"`",`"`",TEXT(EDATE(In_Start,F$sr-1),`"mmm-yy`"))" $null "str"))
        $row.Add((New-CellF "R$sr" 47  "IF(K$sr=`"`",`"`",TEXT(EDATE(In_Start,K$sr-1),`"mmm-yy`"))" $null "str"))
        $row.Add((New-CellF "S$sr" 47  "IF(M$sr=`"`",`"`",TEXT(EDATE(In_Start,M$sr-1),`"mmm-yy`"))" $null "str"))
        $row.Add((New-CellF "T$sr" $sPctCalc "IF(`$D$sr<>`"Y`",`"`",MIN(1,MAX(0,$delivM/MAX(1,M$sr-F$sr+1))))"))
        $row.Add((New-CellF "U$sr" $sBadge "IF(`$D$sr<>`"Y`",`"`",IF(1+$detDA+$detBuf>G$sr-H$sr,`"DA-Gated`",IF($delivM>$sellOut,`"Construction-Led`",IF(AND(Prog_QPSLink=`"Y`",K${hr}>0),`"QPS-Gated`",`"Sales-Led`"))))" $null "str"))
        $row.Add((New-CellF "IL$sr" 315 "IF(D$sr=`"Y`",`"Show`",`"Hide`")" $null "str"))
    }

    # Row 90 spacer
    $r90 = Add-Row 90 @{ ht = "8"; customHeight = "1" }
    $r90.Add((New-CellStr "IL90" 315 (Add-S "Show")))

    # --- Rows 91..96: How the Critical Path Works ---
    $r91 = Add-Row 91 @{ ht = "16"; customHeight = "1" }
    $r91.Add((New-CellBlank "A91" 360))
    $r91.Add((New-CellStr "B91" 35 (Add-S "HOW THE CRITICAL PATH WORKS")))
    for ($c = 3; $c -le 21; $c++) { $r91.Add((New-CellBlank "$(Col-Letter $c)91" 35)) }
    $r91.Add((New-CellStr "IL91" 315 (Add-S "Show")))

    $notes = @(
        "1. Basic mode applies Global assumptions to all stages. Detailed mode unhides the Stage Matrix (rows 25-35) pre-filled with mint-green links you can overtype per stage.",
        "2. Sales Rate Mode: Global (single rate), By Year (20-year market cycle table, rows 20-23), or By Stage (row 27 in Detailed mode). Loans QPS dates automatically follow the same sales curve.",
        "3. When 'Link civil commencement to Loans QPS?' = Y, stages with a Construction Loan trigger civils from QPS minus Lead-In (Auto Equity Nexus or Manual months). Stages without a loan fall back to % pre-sold.",
        "4. Auto Equity Nexus uses a live non-circular formula with zero circularity. Click 'Align Exact QPS & Equity Nexus' in the xFEASO sidebar to match exact escalated Loans QPS & Funding monthly civil spend.",
        "5. Critical Driver badges highlight the binding constraint per stage: DA-Gated (orange), QPS-Gated (amber), Construction-Led (blue), or Sales-Led (green)."
    )
    for ($ni = 0; $ni -lt $notes.Count; $ni++) {
        $rn = 92 + $ni
        $rr = Add-Row $rn @{ ht = "15"; customHeight = "1" }
        $rr.Add((New-CellBlank "A$rn" 360))
        $rr.Add((New-CellStr "B$rn" 334 (Add-S $notes[$ni])))
        for ($c = 3; $c -le 21; $c++) { $rr.Add((New-CellBlank "$(Col-Letter $c)$rn" 315)) }
        $rr.Add((New-CellStr "IL$rn" 315 (Add-S "Show")))
        Add-Merge $mc "B${rn}:U${rn}"
    }

    # --- Rows 100..154: Permanently Hidden Helper Block (Zero Circularity) ---
    $r100 = Add-Row 100 @{ hidden = "1" }
    $r100.Add((New-CellStr "B100" 315 (Add-S "HELPER BLOCK - DO NOT EDIT (240m sales curve & non-circular QPS/Equity Nexus)")))

    $r101 = Add-Row 101 @{ hidden = "1" }
    $r101.Add((New-CellStr "B101" 315 (Add-S "MthlySales")))
    for ($m = 1; $m -le 240; $m++) {
        $col = Col-Letter (5 + $m)
        $yrIdx = [math]::Min(20, [int][math]::Floor(($m - 1) / 12) + 1)
        $r101.Add((New-CellF "${col}101" 315 "IF($m<Prog_PS,0,INDEX(`$F`$23:`$Y`$23,1,$yrIdx))"))
    }

    $r102 = Add-Row 102 @{ hidden = "1" }
    $r102.Add((New-CellStr "B102" 315 (Add-S "CumSales")))
    for ($m = 1; $m -le 240; $m++) {
        $col = Col-Letter (5 + $m)
        if ($m -eq 1) {
            $r102.Add((New-CellF "${col}102" 315 "${col}101"))
        } else {
            $prev = Col-Letter (4 + $m)
            $r102.Add((New-CellF "${col}102" 315 "${prev}102+${col}101"))
        }
    }

    $r104 = Add-Row 104 @{ hidden = "1" }
    $hlpHdrs = @("CumPriorLots","CumPriorMths","EffRate","LoanRowIdx","UnescCost","UnescCiv","UnescNetRev","EstLimit","EstQPSLots","EstQPSMth","AutoLead","AlignedLead")
    for ($h = 0; $h -lt $hlpHdrs.Count; $h++) {
        $r104.Add((New-CellStr "$(Col-Letter (2 + $h))104" 315 (Add-S $hlpHdrs[$h])))
    }

    for ($s = 1; $s -le 50; $s++) {
        $sr = 39 + $s
        $hr = 104 + $s
        $sc = Col-Letter (5 + $s)
        $row = Add-Row $hr @{ hidden = "1" }

        # B: CumPriorLots
        $row.Add((New-CellF "B$hr" 315 "SUM(`$E`$39:E$($sr - 1))"))
        # C: CumPriorStageMonths (for By Stage)
        if ($s -eq 1) {
            $row.Add((New-CellF "C$hr" 315 "0"))
        } else {
            $prevSc = Col-Letter (4 + $s)
            $row.Add((New-CellF "C$hr" 315 "C$($hr - 1)+IF(N(E$($sr - 1))=0,0,IF(N(${prevSc}`$27)>0,N(E$($sr - 1))/N(${prevSc}`$27),0))"))
        }
        # D: EffectiveSalesRate
        $row.Add((New-CellF "D$hr" 315 "IF(Prog_SalesMode=`"By Stage`",IF(Prog_Mode=`"Detailed`",N(${sc}`$27),Prog_Rate),IF(Prog_SalesMode=`"By Year`",INDEX(`$F`$23:`$Y`$23,1,MIN(20,INT((MAX(1,N(F$sr))-1)/12)+1)),Prog_Rate))"))
        # E: LoanRowIdx (1-based index into Loans!IQ14:IQ33 where sec_code="S" and stg_idx=s)
        $row.Add((New-CellF "E$hr" 315 "IFERROR(MATCH(1,INDEX((Loans!`$IQ`$14:`$IQ`$33=`"S`")*(Loans!`$IR`$14:`$IR`$33=$s),0),0),0)"))
        # F: UnescStageCost (Prof + Civil + Stat from Costs Col H - NO CP dependency!)
        $row.Add((New-CellF "F$hr" 315 "SUMIF(Costs!`$T`$260:`$T`$1173,$s,Costs!`$H`$260:`$H`$1173)"))
        # G: UnescStageCivilCost (Civil from Costs Col H)
        $row.Add((New-CellF "G$hr" 315 "SUMIF(Costs!`$T`$567:`$T`$866,$s,Costs!`$H`$567:`$H`$866)"))
        # H: UnescStageNetRev (Revenue!I/(1+GST))
        $row.Add((New-CellF "H$hr" 315 "N(INDEX(Revenue!`$I`$7:`$I`$56,$s))/(1+In_GSTRate)"))
        # I: EstLoanLimit (pure inputs + unescalated cost/rev + land share)
        $landShare = "IF(SUM(Stg_NDA)=0,0,In_Price*INDEX(Stg_NDA,$s)/SUM(Stg_NDA))"
        $lcrLim = "(F$hr+$landShare)*N(INDEX(Loans!`$N`$14:`$N`$33,E$hr))"
        $lvrLim = "H$hr*N(INDEX(Loans!`$Q`$14:`$Q`$33,E$hr))"
        $row.Add((New-CellF "I$hr" 315 "IF(E$hr=0,0,IF(INDEX(Loans!`$F`$14:`$F`$33,E$hr)=`"Fixed amount`",N(INDEX(Loans!`$S`$14:`$S`$33,E$hr)),IF(INDEX(Loans!`$F`$14:`$F`$33,E$hr)=`"LCR only`",$lcrLim,IF(INDEX(Loans!`$F`$14:`$F`$33,E$hr)=`"LVR only`",$lvrLim,MIN($lcrLim,$lvrLim)))))"))
        # J: EstQPSLots
        $row.Add((New-CellF "J$hr" 315 "IF(E$hr=0,0,IF(OR(N(INDEX(Loans!`$Q`$39:`$Q`$58,E$hr))*I$hr<=0,N(E$sr)<=0),0,ROUNDUP(N(INDEX(Loans!`$Q`$39:`$Q`$58,E$hr))*I$hr/MAX(1,H$hr/MAX(1,N(E$sr))),0)))"))
        # K: EstQPSMonth (manual R39:R58 overrides formula; By Year uses MATCH on CumSales)
        $qpsByYr = "IF(B$hr+J$hr<=0,F$sr,IF(B$hr+J$hr<=`$F`$102,1,IF(B$hr+J$hr>MAX(`$F`$102:`$IK`$102),240,IFERROR(MATCH(B$hr+J$hr-0.0001,`$F`$102:`$IK`$102,1)+1,240))))"
        $row.Add((New-CellF "K$hr" 315 "IF(E$hr=0,0,IF(N(INDEX(Loans!`$R`$39:`$R`$58,E$hr))>0,N(INDEX(Loans!`$R`$39:`$R`$58,E$hr)),IF(J$hr<=0,0,IF(Prog_SalesMode=`"By Year`",$qpsByYr,F$sr+IF(D$hr>0,ROUNDUP(J$hr/D$hr,0)-1,0)))))"))
        # L: AutoEquityLeadIn (non-circular live Equity Nexus approximation)
        $eqInPct  = "IF(INDEX(Loans!`$K`$39:`$K`$58,E$hr)=`"`",1,MIN(1,MAX(0,N(INDEX(Loans!`$K`$39:`$K`$58,E$hr)))))"
        $preCiv   = "($landShare+SUMIF(Costs!`$T`$260:`$T`$559,$s,Costs!`$H`$260:`$H`$559)*IF(Prog_Mode=`"Detailed`",N(${sc}`$33),Prog_PF))"
        $eqReq    = "($eqInPct*MAX(0,(F$hr+$landShare)-I$hr))"
        $effCT    = "MAX(1,IF(Prog_Mode=`"Detailed`",N(${sc}`$31),Prog_CT))"
        $row.Add((New-CellF "L$hr" 315 "IF(OR(E$hr=0,G$hr<=0),0,MAX(0,MIN($effCT-1,INT(MAX(0,$eqReq-$preCiv)/MAX(1,G$hr/$effCT)))))"))
        # M: SidebarAlignedLeadIn (unlocked blank; written only by exact sidebar solver)
        $row.Add((New-CellBlank "M$hr" 41))
    }

    $mc.SetAttributeValue("count", [string](@($mc.Elements($NsM + "mergeCell")).Count))

    # Remove old CFs & DVs, add clean new ones
    foreach ($old in @($cpRoot.Elements($NsM + "conditionalFormatting"))) { $old.Remove() }
    $prio = 0
    # Inactive rows in Schedule hidden with white font
    Add-CfExpr $cpRoot "B40:U89" 17 '$D40<>"Y"' ([ref]$prio)
    # Over-240m red warning on Settle start (M40:M89) & G18
    Add-CfExpr $cpRoot "M40:M89" 80 'AND($D40="Y",N(M40)>240)' ([ref]$prio)
    Add-CfExpr $cpRoot "G18" 80 'AND(ISNUMBER(G18),G18>In_Horizon)' ([ref]$prio)
    # Driver badges on U40:U89 and S8:U8
    Add-CfExpr $cpRoot "U40:U89" 59 'U40="Sales-Led"' ([ref]$prio)
    Add-CfExpr $cpRoot "U40:U89" 81 'U40="DA-Gated"' ([ref]$prio)
    Add-CfExpr $cpRoot "U40:U89" 82 'U40="QPS-Gated"' ([ref]$prio)
    Add-CfExpr $cpRoot "U40:U89" 83 'U40="Construction-Led"' ([ref]$prio)
    Add-CfExpr $cpRoot "S8:U8"   59 '$S$8="Sales-Led"' ([ref]$prio)
    Add-CfExpr $cpRoot "S8:U8"   81 '$S$8="DA-Gated"' ([ref]$prio)
    Add-CfExpr $cpRoot "S8:U8"   82 '$S$8="QPS-Gated"' ([ref]$prio)
    Add-CfExpr $cpRoot "S8:U8"   83 '$S$8="Construction-Led"' ([ref]$prio)
    # Sales Rate by Year CF (linked mint vs manual cream, inactive grey)
    Add-CfExpr $cpRoot "F23:Y23" 65 'COLUMN()-5>ROUNDUP(In_Horizon/12,0)' ([ref]$prio)
    Add-CfExpr $cpRoot "F23:Y23" 66 'AND(COLUMN()-5<=ROUNDUP(In_Horizon/12,0),_xlfn.ISFORMULA(F23))' ([ref]$prio)
    Add-CfExpr $cpRoot "F23:Y23" 67 'AND(COLUMN()-5<=ROUNDUP(In_Horizon/12,0),NOT(_xlfn.ISFORMULA(F23)))' ([ref]$prio)
    # Detailed Stage Matrix CF (inactive grey + conditional row grey + linked mint vs manual cream)
    Add-CfExpr $cpRoot "F27:BC35" 65 'COLUMN()-5>In_NStages' ([ref]$prio)
    Add-CfExpr $cpRoot "F27:BC27" 65 'Prog_SalesMode<>"By Stage"' ([ref]$prio)
    Add-CfExpr $cpRoot "F35:BC35" 65 'OR(Prog_QPSLink<>"Y",Prog_QPSMode<>"Manual")' ([ref]$prio)
    Add-CfExpr $cpRoot "F27:BC35" 66 'AND(COLUMN()-5<=In_NStages,_xlfn.ISFORMULA(F27))' ([ref]$prio)
    Add-CfExpr $cpRoot "F27:BC35" 67 'AND(COLUMN()-5<=In_NStages,NOT(_xlfn.ISFORMULA(F27)))' ([ref]$prio)
    # Inactive manual QPS lead-in input on Global card
    Add-CfExpr $cpRoot "G16" 65 'OR(G15<>"Y",K15<>"Manual")' ([ref]$prio)
    Add-CfExpr $cpRoot "G7"  65 'G15="Y"' ([ref]$prio)

    # DataValidations
    $dvs = $cpRoot.Element($NsM + "dataValidations")
    if ($null -eq $dvs) { $dvs = New-Elem "dataValidations"; $cpRoot.Add($dvs) }
    $dvs.RemoveNodes()
    $dvs.Add((New-Dv "whole"   "G5"                     "1"                      "greaterThanOrEqual"))
    $dvs.Add((New-Dv "decimal" "G6 F23:Y23 F27:BC27"    "0"                      "greaterThanOrEqual"))
    $dvs.Add((New-Dv "decimal" "G7 G12 F28:BC28 F33:BC33" "0"                    "between"))
    $dvs.Elements($NsM + "dataValidation") | Select-Object -Last 1 | ForEach-Object { $_.Add((New-Elem "formula2" @{} "1")) }
    $dvs.Add((New-Dv "whole"   "G8:G10 G13:G14 G16 F29:BC32 F34:BC35" "0"        "greaterThanOrEqual"))
    $dvs.Add((New-Dv "list"    "G15"                    "L_YN"))
    $dvs.Add((New-Dv "list"    "K6"                     '"Global,By Year,By Stage"'))
    $dvs.Add((New-Dv "list"    "K15"                    '"Auto,Manual"'))
    $dvs.Add((New-Dv "list"    "G17"                    '"Basic,Detailed"'))
    $dvs.SetAttributeValue("count", [string](@($dvs.Elements($NsM + "dataValidation")).Count))

    # Ensure sheetProtection has NO objects="1"
    $sp = $cpRoot.Element($NsM + "sheetProtection")
    if ($null -ne $sp -and $null -ne $sp.Attribute("objects")) { $sp.Attribute("objects").Remove() }

    Sort-WorksheetChildren $cpRoot

    # 6. Upgrade Loans!IS14:IS33 to follow By Year & By Stage sales curves (zero circularity!)
    $lnDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Loans"]))
    $lnSd = $lnDoc.Root.Element($NsM + "sheetData")
    $lnUpdated = 0
    for ($r = 14; $r -le 33; $r++) {
        $fRow = $r + 25
        $cell = $lnSd.Descendants($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "IS$r" } | Select-Object -First 1
        if ($null -eq $cell) { throw "Loans!IS$r not found" }
        $fEl = $cell.Element($NsM + "f")
        if ($null -eq $fEl) { throw "Loans!IS$r has no formula" }

        $sLots = "N(Q$fRow)*N(T$r)/MAX(1,IF(INDEX(`$D`$119:`$D`$168,IR$r)=0,1,INDEX(`$F`$119:`$F`$168,IR$r)/INDEX(`$D`$119:`$D`$168,IR$r)))"
        $sTgt  = "INDEX('Critical Path'!`$B`$105:`$B`$154,IR$r)+$sLots"
        $sByYr = "IF($sTgt<=INDEX(Prog_CumSales,1),1,IF($sTgt>MAX(Prog_CumSales),240,IFERROR(MATCH($sTgt-0.0001,Prog_CumSales,1)+1,240)))"
        $sRate = "IF(AND(Prog_Mode=`"Detailed`",Prog_SalesMode=`"By Stage`"),N(INDEX(Prog_StgRate,IR$r)),N(Prog_Rate))"
        $sCalc = "IF(Prog_SalesMode=`"By Year`",$sByYr,INDEX(Prog_PreSale,IR$r)+ROUNDUP($sLots/MAX(0.01,$sRate),0)-1)"

        $wLots = "N(Q$fRow)*N(T$r)/MAX(1,IF(Rev_TotLots=0,1,Funding!`$E`$9/Rev_TotLots))"
        $wByYr = "IF($wLots<=INDEX(Prog_CumSales,1),1,IF($wLots>MAX(Prog_CumSales),240,IFERROR(MATCH($wLots-0.0001,Prog_CumSales,1)+1,240)))"
        $wCalc = "IF(Prog_SalesMode=`"By Year`",$wByYr,Prog_PS+ROUNDUP($wLots/MAX(0.01,N(Prog_Rate)),0)-1)"

        $fEl.Value = "IF(IQ$r=`"`",0,IF(N(R$fRow)>0,R$fRow,IF(OR(N(Q$fRow)*N(T$r)<=0,AND(IQ$r<>`"S`",IQ$r<>`"W`"),AND(Prog_SalesMode<>`"By Year`",Prog_SalesMode<>`"By Stage`",N(Prog_Rate)<=0)),0,IF(IQ$r=`"S`",$sCalc,$wCalc))))"
        $lnUpdated++
    }
    Write-Host "  [5/5] Loans!IS14:IS33 upgraded ($lnUpdated formulas)"

    # Update sharedStrings uniqueCount & count (count stays valid as >= uniqueCount; set both cleanly)
    $sstDoc.Root.SetAttributeValue("uniqueCount", [string]$strCount)
    $sstDoc.Root.SetAttributeValue("count", [string]$strCount)

    $patched = @{
        "xl/sharedStrings.xml"       = To-XmlBytes $sstDoc
        "xl/styles.xml"              = To-XmlBytes $stDoc
        "xl/workbook.xml"            = To-XmlBytes $wbDoc
        $sheetPaths["Costs"]         = To-XmlBytes $coDoc
        $sheetPaths["Critical Path"] = To-XmlBytes $cpDoc
        $sheetPaths["Loans"]         = To-XmlBytes $lnDoc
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
