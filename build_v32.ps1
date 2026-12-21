# Build AU_Land_Feaso_Template_v32.xlsx from AU_Land_Feaso_Template_v31.xlsx (25 sheets).
# Surgical OOXML ZIP patcher (NEVER uses openpyxl; pure ASCII script).
#
# Enhancements:
#   1. Costs!V1 = "v32" hidden version marker for Sidebar v0.17 detection.
#   2. xl/styles.xml: heading & banner fonts switched to Bahnschrift (body/numeric stay Arial).
#      Adds 2 Setup cellXfs ($xfC18Mid, $xfC19Bot) with exact cellXfs count update.
#   3. Lists!AW3:AZ90: Curated Australian growth-corridor LGA Council Rates table (87 rows).
#   4. Setup: Adds Local Government Area (LGA) at Row 19 (B19:D19) shifting ONLY B20:D42 -> B21:D43.
#      Council Rates rate in the dollar (C40) becomes live LGA_Rate lookup formula (overtypeable,
#      with _xlfn.ISFORMULA mint/cream conditional formatting).
#      Updates workbook.xml definedNames (9 shifted + 5 new LGA names).
#   5. Loans: Fixes Nil (unsecured) #VALUE! in IQ14/IU14/IV14, adds inactive grey-out CF on
#      S14:S33, N14:N33, Q14:Q33, and adds custom DV on S14:S33 requiring Limit Test = Fixed amount.
#   6. Costs: Hides all 14 legacy row-count selector rows (hidden="1", Col V = "Hide").

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v31.xlsx"
$DstXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v32.xlsx"

if (-not (Test-Path $SrcXlsx)) {
    throw "Missing source template: $SrcXlsx"
}

$NsM = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$NsR = [System.Xml.Linq.XNamespace]"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$EnDash = [char]0x2013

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
    try { while ($xr.Read()) { } }
    catch { throw "XML well-formedness error in ${label}: $($_.Exception.Message)" }
    finally { $xr.Close(); $ms.Close() }
}

function Col-ToNum([string]$letters) {
    $n = 0
    foreach ($ch in $letters.ToUpper().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
    return $n
}

function Ensure-SharedString([System.Xml.Linq.XDocument]$sstDoc, [string]$text) {
    $siList = @($sstDoc.Root.Elements($NsM + "si"))
    for ($i = 0; $i -lt $siList.Count; $i++) {
        $children = @($siList[$i].Elements())
        if ($children.Count -eq 1 -and $children[0].Name -eq ($NsM + "t") -and $children[0].Value -eq $text) {
            return $i
        }
    }
    $tEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("t"), $text)
    $newSi = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("si"), $tEl)
    $sstDoc.Root.Add($newSi)
    $oldCnt = [int]$sstDoc.Root.Attribute("count").Value
    $sstDoc.Root.SetAttributeValue("count", [string]($oldCnt + 1))
    $sstDoc.Root.SetAttributeValue("uniqueCount", [string]($siList.Count + 1))
    return $siList.Count
}

function Get-OrCreateRow([System.Xml.Linq.XElement]$sd, [int]$rowNum) {
    $rows = @($sd.Elements($NsM + "row"))
    foreach ($r in $rows) {
        $rn = [int]$r.Attribute("r").Value
        if ($rn -eq $rowNum) { return $r }
        if ($rn -gt $rowNum) {
            $nr = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("row"), (New-Object System.Xml.Linq.XAttribute("r", [string]$rowNum)))
            $r.AddBeforeSelf($nr)
            return $nr
        }
    }
    $nr = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("row"), (New-Object System.Xml.Linq.XAttribute("r", [string]$rowNum)))
    $sd.Add($nr)
    return $nr
}

function Put-CellOrdered([System.Xml.Linq.XElement]$rowEl, [System.Xml.Linq.XElement]$newC) {
    $newRef = $newC.Attribute("r").Value
    $targetIdx = Col-ToNum ($newRef -replace '\d+', '')
    foreach ($c in @($rowEl.Elements($NsM + "c"))) {
        $cRef = $c.Attribute("r").Value
        if ($cRef -eq $newRef) {
            $c.ReplaceWith($newC)
            return
        }
        $cIdx = Col-ToNum ($cRef -replace '\d+', '')
        if ($cIdx -gt $targetIdx) {
            $c.AddBeforeSelf($newC)
            return
        }
    }
    $rowEl.Add($newC)
}

function New-InlineStrCell([string]$ref, [string]$text, [string]$style = "") {
    $c = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"))
    $c.SetAttributeValue("r", $ref)
    if (-not [string]::IsNullOrEmpty($style)) { $c.SetAttributeValue("s", $style) }
    $c.SetAttributeValue("t", "inlineStr")
    $tEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("t"), $text)
    $isEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("is"), $tEl)
    $c.Add($isEl)
    return $c
}

function New-NumCell([string]$ref, [string]$numStr, [string]$style = "") {
    $c = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"))
    $c.SetAttributeValue("r", $ref)
    if (-not [string]::IsNullOrEmpty($style)) { $c.SetAttributeValue("s", $style) }
    $c.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), $numStr)))
    return $c
}

function New-EmptyCell([string]$ref, [string]$style = "") {
    $c = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"))
    $c.SetAttributeValue("r", $ref)
    if (-not [string]::IsNullOrEmpty($style)) { $c.SetAttributeValue("s", $style) }
    return $c
}

function Set-SharedStringCell([System.Xml.Linq.XElement]$sd, [string]$col, [int]$rowNum, [int]$ssIdx, [string]$styleOverride = $null) {
    $rowEl = Get-OrCreateRow $sd $rowNum
    $ref = "$col$rowNum"
    $existing = $rowEl.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq $ref } | Select-Object -First 1
    $st = if (-not [string]::IsNullOrEmpty($styleOverride)) { $styleOverride } elseif ($null -ne $existing -and $null -ne $existing.Attribute("s")) { $existing.Attribute("s").Value } else { "" }
    $nc = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"))
    $nc.SetAttributeValue("r", $ref)
    if (-not [string]::IsNullOrEmpty($st)) { $nc.SetAttributeValue("s", $st) }
    $nc.SetAttributeValue("t", "s")
    $nc.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$ssIdx)))
    Put-CellOrdered $rowEl $nc
}

Write-Host "Opening source template: $SrcXlsx"
$fsIn = [System.IO.File]::Open($SrcXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zin = New-Object System.IO.Compression.ZipArchive($fsIn, [System.IO.Compression.ZipArchiveMode]::Read)

try {
    $wbDoc   = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/workbook.xml"))
    $relsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/_rels/workbook.xml.rels"))
    $sstDoc  = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/sharedStrings.xml"))
    $stDoc   = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/styles.xml"))

    $relMap = @{}
    foreach ($rel in $relsDoc.Root.Elements()) {
        $relMap[$rel.Attribute("Id").Value] = $rel.Attribute("Target").Value.TrimStart("/")
    }
    $sheetPaths = @{}
    foreach ($sh in $wbDoc.Descendants($NsM + "sheet")) {
        $sheetPaths[$sh.Attribute("name").Value] = "xl/" + $relMap[$sh.Attribute($NsR + "id").Value]
    }
    foreach ($req in @("Costs", "Setup", "Lists", "Loans")) {
        if (-not $sheetPaths.ContainsKey($req)) { throw "Required sheet missing: $req" }
    }

    # 1. sharedStrings: ensure v32 and Hide
    $idxV32  = Ensure-SharedString $sstDoc "v32"
    $idxHide = Ensure-SharedString $sstDoc "Hide"
    Write-Host "  [1/6] sharedStrings.xml: v32=$idxV32 Hide=$idxHide (unique=$($sstDoc.Root.Attribute('uniqueCount').Value))"

    # 2. styles.xml: Bahnschrift on heading/banner fonts + 2 Setup cellXfs
    $fontsEl = $stDoc.Root.Element($NsM + "fonts")
    $fontList = @($fontsEl.Elements($NsM + "font"))
    $headingFontIds = @(1, 7, 12, 20, 21, 22, 24, 32, 36, 38, 40, 41, 49, 53, 54, 57, 62, 64, 71, 73, 74, 75)
    foreach ($fi in $headingFontIds) {
        if ($fi -ge $fontList.Count) { throw "Font index $fi out of range ($($fontList.Count))" }
        $nmEl = $fontList[$fi].Element($NsM + "name")
        if ($null -ne $nmEl) { $nmEl.SetAttributeValue("val", "Bahnschrift") }
        else { $fontList[$fi].Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("name"), (New-Object System.Xml.Linq.XAttribute("val", "Bahnschrift"))))) }
    }
    $fontsEl.SetAttributeValue("count", [string]$fontList.Count)

    $xfsEl = $stDoc.Root.Element($NsM + "cellXfs")
    $xfList = @($xfsEl.Elements($NsM + "xf"))
    $xfC18Mid = New-Object System.Xml.Linq.XElement($xfList[415])
    $xfC18Mid.SetAttributeValue("borderId", "1")
    $xfC18Mid.SetAttributeValue("applyBorder", "1")
    $xfsEl.Add($xfC18Mid)
    $idC18Mid = [string]$xfList.Count

    $xfC19Bot = New-Object System.Xml.Linq.XElement($xfList[376])
    $xfC19Bot.SetAttributeValue("borderId", "32")
    $xfC19Bot.SetAttributeValue("applyBorder", "1")
    $xfsEl.Add($xfC19Bot)
    $idC19Bot = [string]($xfList.Count + 1)

    $newXfCount = @($xfsEl.Elements($NsM + "xf")).Count
    $xfsEl.SetAttributeValue("count", [string]$newXfCount)
    Write-Host "  [2/6] styles.xml: $($headingFontIds.Count) heading fonts -> Bahnschrift, cellXfs count=$newXfCount (C18Mid=$idC18Mid, C19Bot=$idC19Bot)"

    # 3. Lists: AU growth-corridor LGA Council Rates table (AW3:AZ90, 87 rows)
    $lsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Lists"]))
    $lsDim = $lsDoc.Root.Element($NsM + "dimension")
    if ($null -ne $lsDim) { $lsDim.SetAttributeValue("ref", "A1:AZ255") }
    $lsSd = $lsDoc.Root.Element($NsM + "sheetData")

    $lgaRows = @(
        # QLD (16 rows, UV/SV)
        @("QLD", "Brisbane City", "0.0052", "SV/UV indicative - check current differential category"),
        @("QLD", "Gold Coast City", "0.0058", "SV/UV indicative - check current differential category"),
        @("QLD", "Moreton Bay City", "0.0055", "SV/UV indicative - check current differential category"),
        @("QLD", "Logan City", "0.0074", "SV/UV indicative - check current differential category"),
        @("QLD", "Ipswich City", "0.0078", "SV/UV indicative - check current differential category"),
        @("QLD", "Sunshine Coast", "0.0054", "SV/UV indicative - check current differential category"),
        @("QLD", "Redland City", "0.0056", "SV/UV indicative - check current differential category"),
        @("QLD", "Toowoomba", "0.0068", "SV/UV indicative - check current differential category"),
        @("QLD", "Townsville City", "0.0085", "SV/UV indicative - check current differential category"),
        @("QLD", "Cairns", "0.0072", "SV/UV indicative - check current differential category"),
        @("QLD", "Fraser Coast", "0.0075", "SV/UV indicative - check current differential category"),
        @("QLD", "Bundaberg", "0.0078", "SV/UV indicative - check current differential category"),
        @("QLD", "Rockhampton", "0.0082", "SV/UV indicative - check current differential category"),
        @("QLD", "Mackay", "0.0080", "SV/UV indicative - check current differential category"),
        @("QLD", "Scenic Rim", "0.0069", "SV/UV indicative - check current differential category"),
        @("QLD", "QLD $EnDash State Default", "0.0065", "QLD indicative default (UV/SV)"),
        # NSW (19 rows, LV)
        @("NSW", "Blacktown City", "0.0036", "LV indicative - check current ad valorem rate"),
        @("NSW", "Camden", "0.0034", "LV indicative - check current ad valorem rate"),
        @("NSW", "Campbelltown City", "0.0044", "LV indicative - check current ad valorem rate"),
        @("NSW", "Liverpool City", "0.0041", "LV indicative - check current ad valorem rate"),
        @("NSW", "Penrith City", "0.0039", "LV indicative - check current ad valorem rate"),
        @("NSW", "The Hills Shire", "0.0024", "LV indicative - check current ad valorem rate"),
        @("NSW", "Hawkesbury City", "0.0038", "LV indicative - check current ad valorem rate"),
        @("NSW", "Wollondilly Shire", "0.0042", "LV indicative - check current ad valorem rate"),
        @("NSW", "Central Coast", "0.0045", "LV indicative - check current ad valorem rate"),
        @("NSW", "Lake Macquarie City", "0.0048", "LV indicative - check current ad valorem rate"),
        @("NSW", "Newcastle City", "0.0046", "LV indicative - check current ad valorem rate"),
        @("NSW", "Maitland City", "0.0052", "LV indicative - check current ad valorem rate"),
        @("NSW", "Cessnock City", "0.0058", "LV indicative - check current ad valorem rate"),
        @("NSW", "Port Stephens", "0.0049", "LV indicative - check current ad valorem rate"),
        @("NSW", "Wollongong City", "0.0044", "LV indicative - check current ad valorem rate"),
        @("NSW", "Shellharbour City", "0.0046", "LV indicative - check current ad valorem rate"),
        @("NSW", "Shoalhaven City", "0.0047", "LV indicative - check current ad valorem rate"),
        @("NSW", "Queanbeyan-Palerang", "0.0045", "LV indicative - check current ad valorem rate"),
        @("NSW", "NSW $EnDash State Default", "0.0042", "NSW indicative default (LV)"),
        # VIC (17 rows, CIV)
        @("VIC", "Casey City", "0.0024", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Wyndham City", "0.0028", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Melton City", "0.0031", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Whittlesea City", "0.0025", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Hume City", "0.0029", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Cardinia Shire", "0.0027", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Mitchell Shire", "0.0034", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Greater Geelong City", "0.0023", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Ballarat City", "0.0033", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Greater Bendigo City", "0.0035", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Mornington Peninsula Shire", "0.0021", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Frankston City", "0.0026", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Baw Baw Shire", "0.0032", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Surf Coast Shire", "0.0022", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Macedon Ranges Shire", "0.0028", "CIV indicative - check current general/vacant rate"),
        @("VIC", "Latrobe City", "0.0041", "CIV indicative - check current general/vacant rate"),
        @("VIC", "VIC $EnDash State Default", "0.0026", "VIC indicative default (CIV)"),
        # WA (13 rows, UV/Englobo)
        @("WA", "Wanneroo City", "0.0052", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Swan City", "0.0056", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Rockingham City", "0.0058", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Kwinana City", "0.0062", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Cockburn City", "0.0054", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Armadale City", "0.0060", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Gosnells City", "0.0057", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Serpentine-Jarrahdale Shire", "0.0059", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Mandurah City", "0.0061", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Joondalup City", "0.0048", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Kalamunda City", "0.0055", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "Bunbury City", "0.0064", "UV/Englobo indicative - check GRV vs UV basis"),
        @("WA", "WA $EnDash State Default", "0.0055", "WA indicative default (UV/Englobo)"),
        # SA (10 rows, CV)
        @("SA", "Playford City", "0.0042", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Salisbury City", "0.0036", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Onkaparinga City", "0.0034", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Mount Barker District", "0.0031", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Gawler Town", "0.0039", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Adelaide Hills", "0.0029", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Alexandrina", "0.0033", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Barossa", "0.0032", "CV indicative - check vacant/primary prod rate"),
        @("SA", "Light Regional", "0.0035", "CV indicative - check vacant/primary prod rate"),
        @("SA", "SA $EnDash State Default", "0.0034", "SA indicative default (CV)"),
        # TAS (6 rows, AAV/CV)
        @("TAS", "Clarence City", "0.0038", "CV-equiv indicative - verify AAV rate"),
        @("TAS", "Hobart City", "0.0035", "CV-equiv indicative - verify AAV rate"),
        @("TAS", "Kingborough", "0.0037", "CV-equiv indicative - verify AAV rate"),
        @("TAS", "Glenorchy City", "0.0044", "CV-equiv indicative - verify AAV rate"),
        @("TAS", "Launceston City", "0.0042", "CV-equiv indicative - verify AAV rate"),
        @("TAS", "TAS $EnDash State Default", "0.0040", "TAS indicative default (CV-equiv)"),
        # ACT (2 rows, UV)
        @("ACT", "ACT Territory (Canberra)", "0.0048", "UV indicative - check ACT general rates"),
        @("ACT", "ACT $EnDash State Default", "0.0048", "ACT indicative default (UV)"),
        # NT (4 rows, UCV)
        @("NT", "Darwin City", "0.0050", "UCV indicative - check NT general rates"),
        @("NT", "Palmerston City", "0.0055", "UCV indicative - check NT general rates"),
        @("NT", "Litchfield", "0.0046", "UCV indicative - check NT general rates"),
        @("NT", "NT $EnDash State Default", "0.0052", "NT indicative default (UCV)")
    )
    if ($lgaRows.Count -ne 87) { throw "Expected 87 LGA rows, got $($lgaRows.Count)" }

    $r3 = Get-OrCreateRow $lsSd 3
    Put-CellOrdered $r3 (New-InlineStrCell "AW3" "State")
    Put-CellOrdered $r3 (New-InlineStrCell "AX3" "Local Government Area (LGA)")
    Put-CellOrdered $r3 (New-InlineStrCell "AY3" "Indicative Rate ($ / $1)")
    Put-CellOrdered $r3 (New-InlineStrCell "AZ3" "Valuation Basis / Notes")

    for ($i = 0; $i -lt $lgaRows.Count; $i++) {
        $rn = 4 + $i
        $rec = $lgaRows[$i]
        $rowEl = Get-OrCreateRow $lsSd $rn
        Put-CellOrdered $rowEl (New-InlineStrCell "AW$rn" $rec[0])
        Put-CellOrdered $rowEl (New-InlineStrCell "AX$rn" $rec[1])
        Put-CellOrdered $rowEl (New-NumCell "AY$rn" $rec[2])
        Put-CellOrdered $rowEl (New-InlineStrCell "AZ$rn" $rec[3])
    }
    Sort-WorksheetChildren $lsDoc.Root
    Write-Host "  [3/6] Lists: populated AW3:AZ90 with $($lgaRows.Count) LGA benchmark rows"

    # 4. Setup: insert Row 19 LGA inside 1. PROJECT & SITE, shifting ONLY B20:D42 -> B21:D43
    $suDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Setup"]))
    $suSd = $suDoc.Root.Element($NsM + "sheetData")

    for ($rn = 42; $rn -ge 20; $rn--) {
        $srcRow = $suSd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq $rn } | Select-Object -First 1
        if ($null -eq $srcRow) { continue }
        $dstRow = Get-OrCreateRow $suSd ($rn + 1)
        $toMove = @($srcRow.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -match '^[BCD]\d+$' })
        foreach ($cell in $toMove) {
            $oldRef = $cell.Attribute("r").Value
            $col = $oldRef -replace '\d+', ''
            $newRn = $rn + 1
            $newRef = "$col$newRn"
            $cell.Remove()
            $cloned = New-Object System.Xml.Linq.XElement($cell)
            $cloned.SetAttributeValue("r", $newRef)

            $fEl = $cloned.Element($NsM + "f")
            if ($newRef -eq "C32" -and $null -ne $fEl) {
                $fEl.Value = "IF(N(C31)>0,C31,C30)"
            } elseif ($newRef -eq "C34" -and $null -ne $fEl) {
                $fEl.Value = "IFERROR(LOOKUP(2,1/((LT_State=In_State)*(LT_From<=C32)),LT_Base+LT_Rate*(C32-LT_From)),0)+IF(AND(In_State=`"WA`",C33=`"Y`"),0.0014*MAX(0,C32-300000),0)"
            } elseif ($newRef -eq "C39" -and $null -ne $fEl) {
                $fEl.Value = "IF(N(C38)>0,C38,C37)"
            } elseif ($newRef -eq "C40") {
                # Replace literal rate with live overtypeable LGA_Rate lookup formula
                $cloned.RemoveNodes()
                $cloned.SetAttributeValue("t", $null)
                $cloned.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("f"), "IFERROR(INDEX(LGA_Rate,MATCH(In_LGA,LGA_Name,0)),IFERROR(INDEX(LGA_Rate,MATCH(In_State&`" $EnDash State Default`",LGA_Name,0)),0.005))")))
            } elseif ($newRef -eq "C41" -and $null -ne $fEl) {
                $fEl.Value = "C39*C40"
            }

            Put-CellOrdered $dstRow $cloned
            # Replace vacated slot in Row 20 with clean spacer cell
            if ($rn -eq 20) {
                Put-CellOrdered $srcRow (New-EmptyCell "$col`20" "360")
            }
        }
    }

    # Update Row 18 borders to middle-row styles
    $r18 = Get-OrCreateRow $suSd 18
    foreach ($pair in @(@("B", "408"), @("C", $idC18Mid), @("D", "409"))) {
        $c = $r18.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "$($pair[0])18" } | Select-Object -First 1
        if ($null -ne $c) { $c.SetAttributeValue("s", $pair[1]) }
    }

    # Populate Row 19 as bottom row of 1. PROJECT & SITE
    $r19 = Get-OrCreateRow $suSd 19
    Put-CellOrdered $r19 (New-InlineStrCell "B19" "Local Government Area (LGA)" "414")
    Put-CellOrdered $r19 (New-InlineStrCell "C19" "QLD $EnDash State Default" $idC19Bot)
    Put-CellOrdered $r19 (New-EmptyCell "D19" "416")

    # Shift Setup merges in cols B..D with startRow >= 20 by +1, and add C19:D19
    $suMerges = $suDoc.Root.Element($NsM + "mergeCells")
    foreach ($mc in $suMerges.Elements($NsM + "mergeCell")) {
        $rf = $mc.Attribute("ref").Value
        if ($rf -match '^([BCD])(\d+):([BCD])(\d+)$') {
            $r1 = [int]$Matches[2]; $r2 = [int]$Matches[4]
            if ($r1 -ge 20) {
                $mc.SetAttributeValue("ref", "$($Matches[1])$($r1 + 1):$($Matches[3])$($r2 + 1)")
            }
        }
    }
    $newMc = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("mergeCell"))
    $newMc.SetAttributeValue("ref", "C19:D19")
    $suMerges.Add($newMc)
    $suMerges.SetAttributeValue("count", [string](@($suMerges.Elements($NsM + "mergeCell")).Count))

    # Shift Setup dataValidations & add C19 -> L_LGA
    $suDvs = $suDoc.Root.Element($NsM + "dataValidations")
    foreach ($dv in $suDvs.Elements($NsM + "dataValidation")) {
        $sq = $dv.Attribute("sqref").Value
        switch ($sq) {
            "C21"     { $dv.SetAttributeValue("sqref", "C22") }
            "C23"     { $dv.SetAttributeValue("sqref", "C24") }
            "C24"     { $dv.SetAttributeValue("sqref", "C25") }
            "C30 C37" { $dv.SetAttributeValue("sqref", "C31 C38") }
            "C32"     {
                $dv.SetAttributeValue("sqref", "C33")
                $f1 = $dv.Element($NsM + "formula1")
                if ($null -ne $f1) { $f1.Value = $f1.Value -replace 'C32', 'C33' }
            }
            "C39"     { $dv.SetAttributeValue("sqref", "C40") }
        }
    }
    $dvLga = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("dataValidation"))
    $dvLga.SetAttributeValue("type", "list")
    $dvLga.SetAttributeValue("allowBlank", "1")
    $dvLga.SetAttributeValue("showInputMessage", "1")
    $dvLga.SetAttributeValue("showErrorMessage", "1")
    $dvLga.SetAttributeValue("errorTitle", "LGA selection")
    $dvLga.SetAttributeValue("error", "Choose an LGA for the selected State (or pick State Default).")
    $dvLga.SetAttributeValue("sqref", "C19")
    $dvLga.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula1"), "L_LGA")))
    $suDvs.Add($dvLga)
    $suDvs.SetAttributeValue("count", [string](@($suDvs.Elements($NsM + "dataValidation")).Count))

    # Shift Setup conditionalFormatting & add C40:D40 _xlfn.ISFORMULA mint/cream CF
    $maxPrio = 0
    foreach ($cf in $suDoc.Root.Elements($NsM + "conditionalFormatting")) {
        $sq = $cf.Attribute("sqref").Value
        switch ($sq) {
            "C23:D23" { $cf.SetAttributeValue("sqref", "C24:D24") }
            "C24:D24" { $cf.SetAttributeValue("sqref", "C25:D25") }
            "B32"     { $cf.SetAttributeValue("sqref", "B33") }
            "C32"     { $cf.SetAttributeValue("sqref", "C33") }
            "D32"     { $cf.SetAttributeValue("sqref", "D33") }
        }
        foreach ($rule in $cf.Elements($NsM + "cfRule")) {
            $p = [int]$rule.Attribute("priority").Value
            if ($p -gt $maxPrio) { $maxPrio = $p }
        }
    }
    $cfC40 = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("conditionalFormatting"))
    $cfC40.SetAttributeValue("sqref", "C40:D40")
    $rMint = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("cfRule"))
    $rMint.SetAttributeValue("type", "expression"); $rMint.SetAttributeValue("dxfId", "66"); $rMint.SetAttributeValue("priority", [string]($maxPrio + 1))
    $rMint.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula"), "_xlfn.ISFORMULA(C40)")))
    $rCream = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("cfRule"))
    $rCream.SetAttributeValue("type", "expression"); $rCream.SetAttributeValue("dxfId", "67"); $rCream.SetAttributeValue("priority", [string]($maxPrio + 2))
    $rCream.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula"), "AND(NOT(ISBLANK(C40)),NOT(_xlfn.ISFORMULA(C40)))")))
    $cfC40.Add($rMint); $cfC40.Add($rCream)
    $suDoc.Root.Add($cfC40)
    Sort-WorksheetChildren $suDoc.Root

    # Update workbook.xml definedNames (9 shifted + 5 new)
    $dnShift = @{
        "In_GSTTreat" = 'Setup!$C$22'
        "In_MSOver"   = 'Setup!$C$24'
        "In_GSTLag"   = 'Setup!$C$25'
        "In_LTValue"  = 'Setup!$C$32'
        "In_MRIT"     = 'Setup!$C$33'
        "In_LTAnnual" = 'Setup!$C$34'
        "In_CRValue"  = 'Setup!$C$39'
        "In_CRRate"   = 'Setup!$C$40'
        "In_CRAnnual" = 'Setup!$C$41'
    }
    $dnShiftedCnt = 0
    foreach ($dn in $wbDoc.Descendants($NsM + "definedName")) {
        $nm = $dn.Attribute("name").Value
        if ($dnShift.ContainsKey($nm)) {
            $dn.Value = $dnShift[$nm]
            $dnShiftedCnt++
        }
    }
    if ($dnShiftedCnt -ne 9) { throw "Expected 9 Setup definedNames shifted, got $dnShiftedCnt" }

    $dnsEl = $wbDoc.Root.Element($NsM + "definedNames")
    $newDns = @(
        @("In_LGA",    'Setup!$C$19'),
        @("LGA_State", 'Lists!$AW$4:$AW$90'),
        @("LGA_Name",  'Lists!$AX$4:$AX$90'),
        @("LGA_Rate",  'Lists!$AY$4:$AY$90'),
        @("L_LGA",     'OFFSET(Lists!$AX$4,MATCH(In_State,LGA_State,0)-1,0,COUNTIF(LGA_State,In_State),1)')
    )
    foreach ($pair in $newDns) {
        $existing = $dnsEl.Elements($NsM + "definedName") | Where-Object { $_.Attribute("name").Value -eq $pair[0] } | Select-Object -First 1
        if ($null -ne $existing) { $existing.Value = $pair[1] }
        else {
            $dnEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("definedName"), $pair[1])
            $dnEl.SetAttributeValue("name", $pair[0])
            $dnsEl.Add($dnEl)
        }
    }
    Write-Host "  [4/6] Setup & workbook.xml: inserted LGA Row 19, shifted B20:D42->B21:D43, C40=LGA_Rate lookup, 9+5 definedNames"

    # 5. Loans: fix Nil (unsecured) #VALUE! + grey-out CFs + S14:S33 custom DV
    $lnDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Loans"]))
    $lnSd = $lnDoc.Root.Element($NsM + "sheetData")
    $r14 = $lnSd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq 14 } | Select-Object -First 1
    $cIQ = $r14.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "IQ14" } | Select-Object -First 1
    $cIU = $r14.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "IU14" } | Select-Object -First 1
    $cIV = $r14.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "IV14" } | Select-Object -First 1

    $fIQ = $cIQ.Element($NsM + "f")
    $fIU = $cIU.Element($NsM + "f")
    $fIV = $cIV.Element($NsM + "f")
    if ($fIQ.Value -notmatch 'IF\(E14="Unsecured","N","S"\)') { throw "Unexpected Loans!IQ14 formula: $($fIQ.Value)" }
    $fIQ.Value = $fIQ.Value -replace 'IF\(E14="Unsecured","N","S"\)', 'IF(OR(E14="Unsecured",E14="Nil (unsecured)"),"N","S")'
    $fIU.Value = 'IF(OR(IQ14="",IQ14="N"),0,IF(IQ14="S",IF(SUM($E$119:$E$168)=0,0,In_Price*INDEX($E$119:$E$168,IR14)/SUM($E$119:$E$168)),In_Price))'
    $fIV.Value = 'IF(OR(IQ14="",IQ14="N"),0,IF(IQ14="S",IF(SUM($F$119:$F$168)=0,0,IF(M39<>"",IFERROR(INDEX($J$14:$J$33,MATCH(M39,$B$14:$B$33,0))*INDEX($F$119:$F$168,IR14)/MAX(1,SUMIFS($P$14:$P$33,$M$39:$M$58,M39)),0),In_Price*INDEX($F$119:$F$168,IR14)/SUM($F$119:$F$168))),In_Price))'

    $lnMaxPrio = 0
    foreach ($cf in $lnDoc.Root.Elements($NsM + "conditionalFormatting")) {
        foreach ($rule in $cf.Elements($NsM + "cfRule")) {
            $p = [int]$rule.Attribute("priority").Value
            if ($p -gt $lnMaxPrio) { $lnMaxPrio = $p }
        }
    }
    foreach ($spec in @(
        @("S14:S33", '$F14<>"Fixed amount"'),
        @("N14:N33", 'OR($F14="LVR only",$F14="Fixed amount")'),
        @("Q14:Q33", 'OR($F14="LCR only",$F14="Fixed amount")')
    )) {
        $lnMaxPrio++
        $cfEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("conditionalFormatting"))
        $cfEl.SetAttributeValue("sqref", $spec[0])
        $crEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("cfRule"))
        $crEl.SetAttributeValue("type", "expression")
        $crEl.SetAttributeValue("dxfId", "18")
        $crEl.SetAttributeValue("priority", [string]$lnMaxPrio)
        $crEl.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula"), $spec[1])))
        $cfEl.Add($crEl)
        $lnDoc.Root.Add($cfEl)
    }

    $lnDvs = $lnDoc.Root.Element($NsM + "dataValidations")
    $dvFix = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("dataValidation"))
    $dvFix.SetAttributeValue("type", "custom")
    $dvFix.SetAttributeValue("allowBlank", "1")
    $dvFix.SetAttributeValue("showInputMessage", "1")
    $dvFix.SetAttributeValue("showErrorMessage", "1")
    $dvFix.SetAttributeValue("errorTitle", "Fixed Limit inactive")
    $dvFix.SetAttributeValue("error", "Select 'Fixed amount' in Limit Test (Col F) to enter a Fixed Limit.")
    $dvFix.SetAttributeValue("sqref", "S14:S33")
    $dvFix.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula1"), '$F14="Fixed amount"')))
    $lnDvs.Add($dvFix)
    $lnDvs.SetAttributeValue("count", [string](@($lnDvs.Elements($NsM + "dataValidation")).Count))
    Sort-WorksheetChildren $lnDoc.Root
    Write-Host "  [5/6] Loans: IQ14/IU14/IV14 Nil (unsecured) fix, 3 inactive CFs, S14:S33 custom DV (count=$($lnDvs.Attribute('count').Value))"

    # 6. Costs: V1='v32' & hide all 14 legacy row-count selector rows
    $coDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $coSd = $coDoc.Root.Element($NsM + "sheetData")
    Set-SharedStringCell $coSd "V" 1 $idxV32
    $legacyRows = @(9, 34, 126, 149, 257, 258, 564, 565, 871, 872, 1178, 1214, 1251, 1252)
    foreach ($rn in $legacyRows) {
        $rowEl = Get-OrCreateRow $coSd $rn
        $rowEl.SetAttributeValue("hidden", "1")
        Set-SharedStringCell $coSd "V" $rn $idxHide
    }
    Sort-WorksheetChildren $coDoc.Root
    Write-Host "  [6/6] Costs: V1='v32', hid $($legacyRows.Count) legacy selector rows (hidden=1, V='Hide')"

    $patched = @{
        "xl/workbook.xml"      = To-XmlBytes $wbDoc
        "xl/sharedStrings.xml" = To-XmlBytes $sstDoc
        "xl/styles.xml"        = To-XmlBytes $stDoc
        $sheetPaths["Lists"]   = To-XmlBytes $lsDoc
        $sheetPaths["Setup"]   = To-XmlBytes $suDoc
        $sheetPaths["Loans"]   = To-XmlBytes $lnDoc
        $sheetPaths["Costs"]   = To-XmlBytes $coDoc
    }
    foreach ($k in $patched.Keys) {
        Assert-XmlWellFormed $patched[$k] $k
    }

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
