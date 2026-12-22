# ==============================================================================
# build_v36.ps1 - Pure-ASCII OOXML Patcher: v35.xlsx -> v36.xlsx
# Moves Cashflow Line View (150-451) and Grouped Stage Breakdown (455-706)
# cleanly ABOVE FUNDING (shifted +600: 159..401 -> 759..1001).
# Adds blank-zero currency format \$#,##0;\(\$#,##0\);"" + Stage/Category fills.
# Updates workbook.xml, chart1.xml, chart2.xml, and Summary (sheet2.xml) refs.
# Costs!V1 -> 'v36'. Never uses openpyxl. Strict CT_Worksheet order.
# ==============================================================================
$ErrorActionPreference = "Stop"

$Root    = "c:\Projects\land-feaso-sidebar"
$SrcXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v35.xlsx"
$DstXlsx = Join-Path $Root "template\AU_Land_Feaso_Template_v36.xlsx"

if (-not (Test-Path $SrcXlsx)) { throw "Source template not found: $SrcXlsx" }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$NsM       = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NsR       = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$NsRels    = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/package/2006/relationships"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$Shift     = 600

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
    $t = $sr.ReadToEnd(); $sr.Close()
    return $t
}

function To-XmlBytes([System.Xml.Linq.XDocument]$doc) {
    $ms = New-Object System.IO.MemoryStream
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = $Utf8NoBom
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false
    $xw = [System.Xml.XmlWriter]::Create($ms, $settings)
    $doc.Save($xw); $xw.Flush(); $xw.Close()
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

function Shift-SameSheetFormula([string]$f, [int]$minRow, [int]$delta) {
    # Shift ONLY same-sheet cell/range references (no Sheet! prefix) with row >= $minRow.
    $pat = '((?:[A-Za-z0-9_]+|''[^'']+'')!)?(\$?[A-Z]{1,3}\$?)(\d+)(:\$?[A-Z]{1,3}\$?(\d+))?'
    return [regex]::Replace($f, $pat, {
        param($m)
        if ($m.Groups[1].Success) { return $m.Value }
        $r1 = [int]$m.Groups[3].Value
        if ($m.Groups[4].Success) {
            $r2 = [int]$m.Groups[5].Value
            $nr1 = if ($r1 -ge $minRow) { $r1 + $delta } else { $r1 }
            $nr2 = if ($r2 -ge $minRow) { $r2 + $delta } else { $r2 }
            $endPart = $m.Groups[4].Value -replace '(\d+)$', "$nr2"
            return "$($m.Groups[2].Value)${nr1}${endPart}"
        }
        if ($r1 -ge $minRow) { return "$($m.Groups[2].Value)$($r1 + $delta)" }
        return $m.Value
    })
}

function Shift-RangeRef([string]$ref, [int]$minRow, [int]$delta) {
    return [regex]::Replace($ref, '([A-Z]{1,3})(\d+)', {
        param($m)
        $rn = [int]$m.Groups[2].Value
        if ($rn -ge $minRow) { return "$($m.Groups[1].Value)$($rn + $delta)" }
        return $m.Value
    })
}

function Shift-ExternalCashflowRefs([string]$txt, [int]$minRow, [int]$delta, [ref]$count) {
    return [regex]::Replace($txt, '(Cashflow!\$?[A-Z]{1,3}\$?)(\d+)(:\$?[A-Z]{1,3}\$?(\d+))?', {
        param($m)
        $r1 = [int]$m.Groups[2].Value
        if ($m.Groups[3].Success) {
            $r2 = [int]$m.Groups[4].Value
            $nr1 = if ($r1 -ge $minRow) { $r1 + $delta } else { $r1 }
            $nr2 = if ($r2 -ge $minRow) { $r2 + $delta } else { $r2 }
            if ($nr1 -ne $r1 -or $nr2 -ne $r2) {
                $count.Value++
                $endPart = $m.Groups[3].Value -replace '(\d+)$', "$nr2"
                return "$($m.Groups[1].Value)${nr1}${endPart}"
            }
            return $m.Value
        } else {
            if ($r1 -ge $minRow) {
                $count.Value++
                return "$($m.Groups[1].Value)$($r1 + $delta)"
            }
            return $m.Value
        }
    })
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
    $strMap = @{}; $strCount = 0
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
        $t.Value = $val; $si.Add($t); $script:sstDoc.Root.Add($si)
        $script:strMap[$val] = $idx; $script:strCount++
        return $idx
    }

    $idxV36     = Add-S "v36"
    $idxLnHdr   = Add-S "LINE-ITEM MONTHLY CASH FLOW  (grouped by Stage & Category - live links to Calc)"
    $idxLnItem  = Add-S "Stage / Category / Line Item"
    $idxLnGl    = Add-S "GL Code"
    $idxStgHdr  = Add-S "STAGE-BY-STAGE CASH FLOW BREAKDOWN  (active stages when 'All stages' selected - Revenue, Dev Costs & Net CF)"
    $idxStgRev  = Add-S "  Gross sales revenue (inc GST)"
    $idxStgCost = Add-S "  Development costs (exc GST)"
    $idxStgNet  = Add-S "  Stage net cash flow (before finance/GST)"
    $idxLnCat   = Add-S "Category"
    $idxLnTot   = Add-S "Total ($)"
    Write-Host "  [1/6] sharedStrings.xml: v36=$idxV36 total=$strCount"

    # 2. styles.xml - blank-zero currency numFmt + Stage/Category fills + 4 cellXfs
    $stDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/styles.xml"))
    $numFmts = $stDoc.Root.Element($NsM + "numFmts")
    $maxNfId = ($numFmts.Elements($NsM + "numFmt") | ForEach-Object { [int]$_.Attribute("numFmtId").Value } | Measure-Object -Maximum).Maximum
    $nfCashBlank = $maxNfId + 1
    $numFmts.Add((New-Elem "numFmt" @{ numFmtId = [string]$nfCashBlank; formatCode = '\$#,##0;\(\$#,##0\);""' }))
    $numFmts.SetAttributeValue("count", [string](@($numFmts.Elements($NsM + "numFmt")).Count))

    $fillsEl = $stDoc.Root.Element($NsM + "fills")
    $fillBase = @($fillsEl.Elements($NsM + "fill")).Count
    function Add-Fill([string]$rgb) {
        $fl = New-Elem "fill"
        $pf = New-Elem "patternFill" @{ patternType = "solid" }
        $pf.Add((New-Elem "fgColor" @{ rgb = $rgb }))
        $pf.Add((New-Elem "bgColor" @{ indexed = "64" }))
        $fl.Add($pf)
        $fillsEl.Add($fl)
        $id = $script:fillBase; $script:fillBase++; return $id
    }
    $fillStgBanner = Add-Fill "FFEAEAE6"
    $fillCatSub    = Add-Fill "FFF7F7F5"
    $fillsEl.SetAttributeValue("count", [string]$fillBase)

    $bordersEl = $stDoc.Root.Element($NsM + "borders")
    $bdBase = @($bordersEl.Elements($NsM + "border")).Count
    $bdStg = New-Elem "border"
    $bdStg.Add((New-Elem "left"))
    $bdStg.Add((New-Elem "right"))
    $tp = New-Elem "top" @{ style = "thin" }; $tp.Add((New-Elem "color" @{ rgb = "FF1F1F1F" }))
    $bt = New-Elem "bottom" @{ style = "thin" }; $bt.Add((New-Elem "color" @{ rgb = "FFA6A6A6" }))
    $bdStg.Add($tp); $bdStg.Add($bt); $bdStg.Add((New-Elem "diagonal"))
    $bordersEl.Add($bdStg)
    $bStgId = $bdBase; $bdBase++
    $bordersEl.SetAttributeValue("count", [string]$bdBase)

    $cellXfs = $stDoc.Root.Element($NsM + "cellXfs")
    $xfBase = @($cellXfs.Elements($NsM + "xf")).Count
    function Add-Xf($el) { $cellXfs.Add($el); $id = $script:xfBase; $script:xfBase++; return $id }

    $sCashBlank = Add-Xf (New-Elem "xf" @{ numFmtId = [string]$nfCashBlank; fontId = "3"; fillId = "0"; borderId = "0"; xfId = "0"; applyNumberFormat = "1"; applyFont = "1" })
    $sCashBlankBold = Add-Xf (New-Elem "xf" @{ numFmtId = [string]$nfCashBlank; fontId = "2"; fillId = "0"; borderId = "0"; xfId = "0"; applyNumberFormat = "1"; applyFont = "1" })
    $sStgBanner = Add-Xf (New-Elem "xf" @{ numFmtId = "0"; fontId = "2"; fillId = [string]$fillStgBanner; borderId = [string]$bStgId; xfId = "0"; applyFont = "1"; applyFill = "1"; applyBorder = "1" })
    $sCatSubHdr = Add-Xf (New-Elem "xf" @{ numFmtId = "0"; fontId = "2"; fillId = [string]$fillCatSub; borderId = "0"; xfId = "0"; applyFont = "1"; applyFill = "1" })
    $cellXfs.SetAttributeValue("count", [string]$xfBase)
    Write-Host "  [2/6] styles.xml: nf=$nfCashBlank fills=$fillBase borders=$bdBase cellXfs=$xfBase"

    # 3. Costs!V1 -> v36
    $coDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $coV1 = $coDoc.Root.Element($NsM + "sheetData").Descendants($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "V1" } | Select-Object -First 1
    $coV1.SetAttributeValue("t", "s")
    $coV1.Element($NsM + "v").Value = [string]$idxV36
    Write-Host "  [3/6] Costs!V1 -> 'v36'"

    # 4. Cashflow: drop old rows >=405, shift 159..401 -> 759..1001, insert Line (150-451) + Stage (455-706) ABOVE Funding!
    $cfDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Cashflow"]))
    $cfRoot = $cfDoc.Root
    $cfSd = $cfRoot.Element($NsM + "sheetData")
    $cfRoot.Element($NsM + "dimension").SetAttributeValue("ref", "A1:IP1001")

    $keptTop = New-Object System.Collections.Generic.List[System.Xml.Linq.XElement]
    $shifted = New-Object System.Collections.Generic.List[System.Xml.Linq.XElement]
    foreach ($row in @($cfSd.Elements($NsM + "row"))) {
        $rn = [int]$row.Attribute("r").Value
        if ($rn -ge 405) { continue } # remove old v35 appended blocks
        if ($rn -le 148) {
            $keptTop.Add($row)
        } elseif ($rn -ge 159) {
            $nr = $rn + $Shift
            $row.SetAttributeValue("r", [string]$nr)
            foreach ($c in $row.Elements($NsM + "c")) {
                $cref = $c.Attribute("r").Value
                if ($cref -match '^([A-Z]+)(\d+)$') {
                    $c.SetAttributeValue("r", "$($Matches[1])$([int]$Matches[2] + $Shift)")
                }
                $fEl = $c.Element($NsM + "f")
                if ($null -ne $fEl) {
                    $refAttr = $fEl.Attribute("ref")
                    if ($null -ne $refAttr) {
                        $refAttr.Value = Shift-RangeRef $refAttr.Value 159 $Shift
                    }
                    if ($fEl.Value) {
                        $fEl.Value = Shift-SameSheetFormula $fEl.Value 159 $Shift
                    }
                }
            }
            $shifted.Add($row)
        }
    }

    $mCols = @()
    for ($ci = 11; $ci -le 250; $ci++) { $mCols += (Col-Letter $ci) }

    # Build Line View block (Rows 150..451, hidden, 0 permanent formulas, pre-styled blank-zero currency!)
    $lineRows = New-Object System.Collections.Generic.List[System.Xml.Linq.XElement]
    $r150 = New-Elem "row" @{ r = "150"; ht = "18"; customHeight = "1"; hidden = "1" }
    $r150.Add((New-CellStr "B150" 35 $idxLnHdr))
    for ($ci = 3; $ci -le 9; $ci++) { $r150.Add((New-CellBlank "$(Col-Letter $ci)150" 36)) }
    $lineRows.Add($r150)

    $r151 = New-Elem "row" @{ r = "151"; ht = "16"; customHeight = "1"; hidden = "1" }
    $r151.Add((New-CellStr "B151" 15 $idxLnCat))
    $r151.Add((New-CellStr "C151" 15 $idxLnItem))
    $r151.Add((New-CellStr "I151" 15 $idxLnTot))
    $r151.Add((New-CellStr "J151" 15 $idxLnGl))
    $lineRows.Add($r151)

    for ($rn = 152; $rn -le 451; $rn++) {
        $rr = New-Elem "row" @{ r = [string]$rn; ht = "15"; customHeight = "1"; hidden = "1" }
        $rr.Add((New-CellBlank "B$rn" 10))
        $rr.Add((New-CellBlank "C$rn" 10))
        $rr.Add((New-CellBlank "I$rn" 139))
        $rr.Add((New-CellBlank "J$rn" 175))
        foreach ($cl in $mCols) { $rr.Add((New-CellBlank "$cl$rn" $sCashBlank)) }
        $lineRows.Add($rr)
    }

    # Build Grouped Stage Breakdown (Rows 455..706, Option B, blank-zero currency!)
    $stgRows = New-Object System.Collections.Generic.List[System.Xml.Linq.XElement]
    $r455 = New-Elem "row" @{ r = "455"; ht = "18"; customHeight = "1" }
    $r455.Add((New-CellStr "B455" 35 $idxStgHdr))
    for ($ci = 3; $ci -le 9; $ci++) { $r455.Add((New-CellBlank "$(Col-Letter $ci)455" 36)) }
    $stgRows.Add($r455)
    $stgRows.Add((New-Elem "row" @{ r = "456"; ht = "6"; customHeight = "1" }))

    for ($s = 1; $s -le 50; $s++) {
        $base = 457 + ($s - 1) * 5
        $hAttr = @{ r = [string]$base; ht = "17"; customHeight = "1" }
        $rAttr1 = @{ r = [string]($base + 1); ht = "15"; customHeight = "1" }
        $rAttr2 = @{ r = [string]($base + 2); ht = "15"; customHeight = "1" }
        $rAttr3 = @{ r = [string]($base + 3); ht = "16"; customHeight = "1" }
        $spAttr = @{ r = [string]($base + 4); ht = "7"; customHeight = "1" }
        if ($s -gt 10) {
            $hAttr["hidden"] = "1"; $rAttr1["hidden"] = "1"; $rAttr2["hidden"] = "1"; $rAttr3["hidden"] = "1"; $spAttr["hidden"] = "1"
        }

        $rh = New-Elem "row" $hAttr
        $rh.Add((New-CellBlank "B$base" $sStgBanner))
        $rh.Add((New-CellF "C$base" $sStgBanner "INDEX(StgName,$s)" "str"))
        for ($ci = 4; $ci -le 9; $ci++) { $rh.Add((New-CellBlank "$(Col-Letter $ci)$base" $sStgBanner)) }
        $stgRows.Add($rh)

        $rRev = New-Elem "row" $rAttr1
        $rRev.Add((New-CellStr "C$($base + 1)" 10 $idxStgRev))
        $rRev.Add((New-CellF "I$($base + 1)" 139 "SUM(K$($base + 1):IP$($base + 1))"))
        $revSrc = 9 + $s
        foreach ($cl in $mCols) { $rRev.Add((New-CellF "$cl$($base + 1)" $sCashBlank "Calc!${cl}${revSrc}")) }
        $stgRows.Add($rRev)

        $rCst = New-Elem "row" $rAttr2
        $rCst.Add((New-CellStr "C$($base + 2)" 10 $idxStgCost))
        $rCst.Add((New-CellF "I$($base + 2)" 139 "SUM(K$($base + 2):IP$($base + 2))"))
        $cstSrc = 1810 + $s
        foreach ($cl in $mCols) { $rCst.Add((New-CellF "$cl$($base + 2)" $sCashBlank "-Calc!${cl}${cstSrc}")) }
        $stgRows.Add($rCst)

        $rNet = New-Elem "row" $rAttr3
        $rNet.Add((New-CellStr "C$($base + 3)" 15 $idxStgNet))
        $rNet.Add((New-CellF "I$($base + 3)" 139 "SUM(K$($base + 3):IP$($base + 3))"))
        foreach ($cl in $mCols) { $rNet.Add((New-CellF "$cl$($base + 3)" $sCashBlankBold "${cl}$($base + 1)+${cl}$($base + 2)")) }
        $stgRows.Add($rNet)

        $stgRows.Add((New-Elem "row" $spAttr))
    }

    # Rebuild sheetData in strict ascending row order
    $cfSd.RemoveNodes()
    foreach ($r in $keptTop)  { $cfSd.Add($r) }
    foreach ($r in $lineRows) { $cfSd.Add($r) }
    foreach ($r in $stgRows)  { $cfSd.Add($r) }
    foreach ($r in $shifted)  { $cfSd.Add($r) }

    # Update conditionalFormatting sqrefs
    foreach ($cf in $cfRoot.Elements($NsM + "conditionalFormatting")) {
        $sq = $cf.Attribute("sqref").Value
        if ($sq -eq "K177:IP308") { $cf.SetAttributeValue("sqref", "K777:IP908") }
        elseif ($sq -eq "K3:IP167") { $cf.SetAttributeValue("sqref", "K3:IP147 K455:IP706") }
    }
    Sort-WorksheetChildren $cfRoot
    Write-Host "  [4/6] Cashflow: Line(150-451, 0 formulas), Stages(455-706), Funding shifted 177->777"

    # 5. Update workbook.xml defined names for shifted Cashflow rows
    $dnsEl = $wbDoc.Root.Element($NsM + "definedNames")
    foreach ($dn in $dnsEl.Elements($NsM + "definedName")) {
        $nm = $dn.Attribute("name").Value
        if ($nm -eq "CF_ChartRows") { $dn.Value = "Cashflow!`$C`$759:`$C`$775" }
        elseif ($nm -eq "Hide_CF")  { $dn.Value = "Cashflow!`$A`$777:`$A`$908" }
    }

    # 6. Update external Cashflow! refs in chart1.xml, chart2.xml, Summary (sheet2.xml)
    $ch1Cnt = 0; $ch2Cnt = 0; $sumCnt = 0
    $ch1Txt = Shift-ExternalCashflowRefs (Read-ZipText $zin "xl/charts/chart1.xml") 159 $Shift ([ref]$ch1Cnt)
    $ch2Txt = Shift-ExternalCashflowRefs (Read-ZipText $zin "xl/charts/chart2.xml") 159 $Shift ([ref]$ch2Cnt)
    $sumTxt = Shift-ExternalCashflowRefs (Read-ZipText $zin "xl/worksheets/sheet2.xml") 159 $Shift ([ref]$sumCnt)
    Write-Host "  [5/6] External Cashflow refs shifted (+600): chart1=$ch1Cnt chart2=$ch2Cnt Summary=$sumCnt"

    $sstDoc.Root.SetAttributeValue("uniqueCount", [string]$strCount)
    $sstDoc.Root.SetAttributeValue("count", [string]$strCount)

    $patched = @{
        "xl/sharedStrings.xml"     = To-XmlBytes $sstDoc
        "xl/styles.xml"            = To-XmlBytes $stDoc
        "xl/workbook.xml"          = To-XmlBytes $wbDoc
        $sheetPaths["Costs"]       = To-XmlBytes $coDoc
        $sheetPaths["Cashflow"]    = To-XmlBytes $cfDoc
        "xl/charts/chart1.xml"     = $Utf8NoBom.GetBytes($ch1Txt)
        "xl/charts/chart2.xml"     = $Utf8NoBom.GetBytes($ch2Txt)
        "xl/worksheets/sheet2.xml" = $Utf8NoBom.GetBytes($sumTxt)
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
    Write-Host "  [6/6] SUCCESS: Built $DstXlsx" -ForegroundColor Green
} finally {
    $zin.Dispose()
    $fsIn.Dispose()
}
