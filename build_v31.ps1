# Build AU_Land_Feaso_Template_v31.xlsx from AU_Land_Feaso_Template_v30.xlsx (25 sheets).
# Surgical OOXML ZIP patcher (NEVER uses openpyxl; NEVER modifies styles.xml).
#
# Enhancements:
#   1. Costs Col K becomes "Spread (M/Q/A/S)" (and "Spread (M/Q/A/S/DS)" on Land Holding).
#        - Standard cost blocks: dropdown "M,Q,A,S" (legacy Y=S, N=M still accepted).
#        - Land Holding rows 1216:1219 (Land Tax & Council Rates): dropdown "M,Q,A",
#          defaulting to "A" (Land Tax 1216:1217) and "Q" (Council Rates 1218:1219).
#        - User Land Holding rows 1220:1245: dropdown "M,Q,A,S,DS" (DS = diminish w/ settlements).
#        - Costs!N1216 / Costs!U1216 updated so DS shows In_LastSettle -> Rev_EndM (DS).
#   2. Standard Fees Col G headers & dataValidations updated to match Costs.
#   3. Revenue Col V (previously hidden) becomes visible "Freq (M/Q/A)" (default "M")
#      for Residential Stages (V7:V56) and Superlots (V62:V111).
#   4. Calc formulas upgraded across all 1,026 cost rows, 100 revenue rows,
#      Land Tax/Rates (1062:1065), User Holding (1066:1091), and Contingency (1164).
#   5. Sets hidden marker Costs!V1 = "v31" for Sidebar v0.16 detection.

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v30.xlsx"
$DstXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v31.xlsx"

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

function Set-SharedStringCell([System.Xml.Linq.XElement]$sd, [string]$col, [int]$rowNum, [int]$ssIdx, [string]$styleOverride = $null) {
    $rowEl = $sd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq $rowNum } | Select-Object -First 1
    if ($null -eq $rowEl) {
        $rowEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("row"), (New-Object System.Xml.Linq.XAttribute("r", [string]$rowNum)))
        $sd.Add($rowEl)
    }
    $ref = "$col$rowNum"
    $cellEl = $rowEl.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq $ref } | Select-Object -First 1
    if ($null -eq $cellEl) {
        $cellEl = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"), (New-Object System.Xml.Linq.XAttribute("r", $ref)))
        $rowEl.Add($cellEl)
    }
    $cellEl.RemoveNodes()
    if ($null -ne $styleOverride) {
        $cellEl.SetAttributeValue("s", $styleOverride)
    }
    $cellEl.SetAttributeValue("t", "s")
    $cellEl.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$ssIdx)))
}

function New-ListDataValidation([string]$sqref, [string]$formula1) {
    $dv = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("dataValidation"))
    $dv.SetAttributeValue("type", "list")
    $dv.SetAttributeValue("allowBlank", "1")
    $dv.SetAttributeValue("showInputMessage", "1")
    $dv.SetAttributeValue("showErrorMessage", "1")
    $dv.SetAttributeValue("sqref", $sqref)
    $f1 = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula1"), $formula1)
    $dv.Add($f1)
    return $dv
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
    foreach ($req in @("Costs", "Revenue", "Standard Fees", "Calc")) {
        if (-not $sheetPaths.ContainsKey($req)) { throw "Required sheet missing: $req" }
    }

    # 1. Shared strings
    $idxV31        = Ensure-SharedString $sstDoc "v31"
    $idxSpread     = Ensure-SharedString $sstDoc "Spread (M/Q/A/S)"
    $idxSpreadHold = Ensure-SharedString $sstDoc "Spread (M/Q/A/S/DS)"
    $idxFreq       = Ensure-SharedString $sstDoc "Freq (M/Q/A)"
    $idxM          = Ensure-SharedString $sstDoc "M"
    $idxQ          = Ensure-SharedString $sstDoc "Q"
    $idxA          = Ensure-SharedString $sstDoc "A"
    Write-Host "  [1/5] sharedStrings.xml: v31=$idxV31 Spread=$idxSpread SpreadHold=$idxSpreadHold Freq=$idxFreq M=$idxM Q=$idxQ A=$idxA (unique=$($sstDoc.Root.Attribute('uniqueCount').Value))"

    # 2. Patch Costs
    $costsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $costsSd = $costsDoc.Root.Element($NsM + "sheetData")
    Set-SharedStringCell $costsSd "V" 1 $idxV31

    $stdSpreadHdrRows = @(129, 153, 165, 177, 189, 201, 213, 225, 237, 252, 259, 566, 873, 1179)
    foreach ($rn in $stdSpreadHdrRows) { Set-SharedStringCell $costsSd "K" $rn $idxSpread }
    Set-SharedStringCell $costsSd "K" 1215 $idxSpreadHold

    # Default Land Holding frequencies: Land Tax = A, Council Rates = Q
    Set-SharedStringCell $costsSd "K" 1216 $idxA
    Set-SharedStringCell $costsSd "K" 1217 $idxA
    Set-SharedStringCell $costsSd "K" 1218 $idxQ
    Set-SharedStringCell $costsSd "K" 1219 $idxQ

    # Update N1216 (si=148) and U1216 (si=152) shared formula masters for DS
    $enDash = [char]0x2013
    $r1216 = $costsSd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq 1216 } | Select-Object -First 1
    $cN1216 = $r1216.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "N1216" } | Select-Object -First 1
    $cU1216 = $r1216.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "U1216" } | Select-Object -First 1
    $fN1216 = $cN1216.Element($NsM + "f")
    $fU1216 = $cU1216.Element($NsM + "f")
    $fN1216.Value = "IF(OR(T1216<0,H1216=0),`"`",IF(K1216=`"DS`",TEXT(EDATE(In_Start,MAX(1,In_LastSettle)-1),`"mmm-yy`")&`" $enDash `"&TEXT(EDATE(In_Start,MAX(1,Rev_EndM)-1),`"mmm-yy`")&`" (DS)`",TEXT(EDATE(In_Start,MAX(1,N(I1216))-1),`"mmm-yy`")&IF(MAX(1,N(J1216))>1,`" $enDash `"&TEXT(EDATE(In_Start,MAX(1,N(I1216))+MAX(1,N(J1216))-1-1),`"mmm-yy`"),`"`")))"
    $fU1216.Value = "IF(OR(T1216<0,H1216=0),0,IF(K1216=`"DS`",Rev_EndM,MAX(1,N(I1216))+MAX(1,N(J1216))-1))"

    # Update Costs dataValidations (remove K from L_YN, add 3 Spread validations)
    $costsDvs = $costsDoc.Root.Element($NsM + "dataValidations")
    foreach ($dv in @($costsDvs.Elements($NsM + "dataValidation"))) {
        $f1 = $dv.Element($NsM + "formula1")
        if ($null -ne $f1 -and $f1.Value -eq "L_YN") {
            $tokens = $dv.Attribute("sqref").Value.Split(" ", [System.StringSplitOptions]::RemoveEmptyEntries)
            $newTokens = New-Object System.Collections.Generic.List[string]
            foreach ($tok in $tokens) {
                switch -Regex ($tok) {
                    '^K130:L147$' { $newTokens.Add('L130:L147'); break }
                    '^K253$'      { $newTokens.Add('L253'); break }
                    '^K260:L559$' { $newTokens.Add('L260:L559'); break }
                    '^K567:L866$' { $newTokens.Add('L567:L866'); break }
                    '^K874:L1173$' { $newTokens.Add('L874:L1173'); break }
                    '^K1180:L1209$' { $newTokens.Add('L1180:L1209'); break }
                    '^K1216:L1245$' { $newTokens.Add('L1216:L1245'); break }
                    '^K(\d+):M(\d+)$' { $newTokens.Add("L$($Matches[1]):M$($Matches[2])"); break }
                    default       { $newTokens.Add($tok); break }
                }
            }
            $dv.SetAttributeValue("sqref", ($newTokens -join " "))
        }
    }
    $costsDvs.Add((New-ListDataValidation "K130:K147 K154:K159 K166:K171 K178:K183 K190:K195 K202:K207 K214:K219 K226:K231 K238:K243 K253 K260:K559 K567:K866 K874:K1173 K1180:K1209" '"M,Q,A,S"'))
    $costsDvs.Add((New-ListDataValidation "K1216:K1219" '"M,Q,A"'))
    $costsDvs.Add((New-ListDataValidation "K1220:K1245" '"M,Q,A,S,DS"'))
    $costsDvs.SetAttributeValue("count", [string](@($costsDvs.Elements($NsM + "dataValidation")).Count))
    Sort-WorksheetChildren $costsDoc.Root
    Write-Host "  [2/5] Costs: V1='v31', K headers & Land Tax=A / Rates=Q, N1216/U1216 DS-aware, DV count=$($costsDvs.Attribute('count').Value)"

    # 3. Patch Standard Fees
    $sfDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Standard Fees"]))
    $sfSd = $sfDoc.Root.Element($NsM + "sheetData")
    foreach ($rn in @(5, 59, 214, 268, 423, 477, 582)) { Set-SharedStringCell $sfSd "G" $rn $idxSpread }
    Set-SharedStringCell $sfSd "G" 615 $idxSpreadHold

    $sfDvs = $sfDoc.Root.Element($NsM + "dataValidations")
    foreach ($dv in @($sfDvs.Elements($NsM + "dataValidation"))) {
        $f1 = $dv.Element($NsM + "formula1")
        if ($null -ne $f1 -and $f1.Value -eq "L_YN") {
            $tokens = $dv.Attribute("sqref").Value.Split(" ", [System.StringSplitOptions]::RemoveEmptyEntries)
            $newTokens = New-Object System.Collections.Generic.List[string]
            foreach ($tok in $tokens) {
                if ($tok -match '^G(\d+):H(\d+)$') {
                    $rA = [int]$Matches[1]; $rB = [int]$Matches[2]
                    $newTokens.Add("H$rA`:H$rB")
                    # Keep Bonds G651:G700 and G705:G804 on L_YN
                    if ($rA -ge 651) { $newTokens.Add("G$rA`:G$rB") }
                } else {
                    $newTokens.Add($tok)
                }
            }
            $dv.SetAttributeValue("sqref", ($newTokens -join " "))
        }
    }
    $sfDvs.Add((New-ListDataValidation "G6:G55 G60:G209 G215:G264 G269:G418 G424:G473 G478:G577 G583:G610" '"M,Q,A,S"'))
    $sfDvs.Add((New-ListDataValidation "G616:G645" '"M,Q,A,S,DS"'))
    $sfDvs.SetAttributeValue("count", [string](@($sfDvs.Elements($NsM + "dataValidation")).Count))
    Sort-WorksheetChildren $sfDoc.Root
    Write-Host "  [3/5] Standard Fees: G headers & DV updated (count=$($sfDvs.Attribute('count').Value))"

    # 4. Patch Revenue (unhide Col V = Freq (M/Q/A), default "M")
    $revDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Revenue"]))
    $revCols = $revDoc.Root.Element($NsM + "cols")
    $col21 = $revCols.Elements($NsM + "col") | Where-Object { $_.Attribute("min").Value -eq "21" -and $_.Attribute("max").Value -eq "21" } | Select-Object -First 1
    if ($null -eq $col21) { throw "Revenue col 21 (U) not found" }
    $col21.SetAttributeValue("width", "34")

    $col22_33 = $revCols.Elements($NsM + "col") | Where-Object { $_.Attribute("min").Value -eq "22" -and $_.Attribute("max").Value -eq "33" } | Select-Object -First 1
    if ($null -eq $col22_33) { throw "Revenue cols 22..33 not found" }
    $colV = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("col"))
    $colV.SetAttributeValue("min", "22")
    $colV.SetAttributeValue("max", "22")
    $colV.SetAttributeValue("width", "11")
    $colV.SetAttributeValue("customWidth", "1")
    $col22_33.AddBeforeSelf($colV)
    $col22_33.SetAttributeValue("min", "23")

    $revSd = $revDoc.Root.Element($NsM + "sheetData")
    function Col-Index([string]$cellRef) {
        $letters = ($cellRef -replace '\d+', '').ToUpper()
        $num = 0
        foreach ($ch in $letters.ToCharArray()) { $num = $num * 26 + ([int]$ch - 64) }
        return $num
    }
    function Insert-CellOrdered([System.Xml.Linq.XElement]$rowEl, [string]$col, [int]$rowNum, [string]$style, [int]$ssIdx) {
        $ref = "$col$rowNum"
        $targetIdx = Col-Index $ref
        $existing = $rowEl.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq $ref } | Select-Object -First 1
        if ($null -ne $existing) {
            $existing.RemoveNodes()
            $existing.SetAttributeValue("s", $style)
            $existing.SetAttributeValue("t", "s")
            $existing.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$ssIdx)))
            return
        }
        $newC = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"))
        $newC.SetAttributeValue("r", $ref)
        $newC.SetAttributeValue("s", $style)
        $newC.SetAttributeValue("t", "s")
        $newC.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$ssIdx)))
        $after = $rowEl.Elements($NsM + "c") | Where-Object { (Col-Index $_.Attribute("r").Value) -gt $targetIdx } | Select-Object -First 1
        if ($null -ne $after) { $after.AddBeforeSelf($newC) } else { $rowEl.Add($newC) }
    }

    $revRowsAdded = 0
    foreach ($rowEl in $revSd.Elements($NsM + "row")) {
        $rn = [int]$rowEl.Attribute("r").Value
        if ($rn -eq 6 -or $rn -eq 61) {
            $uCell = $rowEl.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq "U$rn" } | Select-Object -First 1
            if ($null -ne $uCell) { $uCell.SetAttributeValue("s", "462") }
            Insert-CellOrdered $rowEl "V" $rn "465" $idxFreq
        } elseif (($rn -ge 7 -and $rn -le 56) -or ($rn -ge 62 -and $rn -le 111)) {
            Insert-CellOrdered $rowEl "V" $rn "48" $idxM
            $revRowsAdded++
        }
    }
    if ($revRowsAdded -ne 100) { throw "Expected 100 Revenue V cells added, got $revRowsAdded" }

    $revDvs = $revDoc.Root.Element($NsM + "dataValidations")
    $revDvs.Add((New-ListDataValidation "V7:V56 V62:V111" '"M,Q,A"'))
    $revDvs.SetAttributeValue("count", [string](@($revDvs.Elements($NsM + "dataValidation")).Count))
    Sort-WorksheetChildren $revDoc.Root
    Write-Host "  [4/5] Revenue: unhid Col V 'Freq (M/Q/A)', populated $revRowsAdded rows='M', DV count=$($revDvs.Attribute('count').Value)"

    # 5. Patch Calc (raw XML regex for speed + exact count assertions + XmlReader check)
    $calcRaw = Read-ZipText $zin $sheetPaths["Calc"]

    # 5a. Calc!H for 1,026 cost rows
    $cCostH = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(Costs!K(\d+)="Y","Y","N"\)&amp;IF\(Costs!L\1="Y","Y","N"\)', {
        param($m)
        $script:cCostH++
        $rn = $m.Groups[1].Value
        return "IF(OR(Costs!K$rn=`"Y`",Costs!K$rn=`"S`"),`"S`",IF(Costs!K$rn=`"Q`",`"Q`",IF(Costs!K$rn=`"A`",`"A`",IF(Costs!K$rn=`"DS`",`"D`",`"M`"))))&amp;IF(Costs!L$rn=`"Y`",`"Y`",`"N`")"
    })
    if ($cCostH -ne 1026) { throw "Expected 1026 Calc cost H formulas, got $cCostH" }

    # 5b. Calc!H for 100 revenue rows
    $cRevH = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(Revenue!O(\d+)="Y","Y","N"\)&amp;IF\(Revenue!P\1="Y","Y","N"\)', {
        param($m)
        $script:cRevH++
        $rn = $m.Groups[1].Value
        return "IF(Revenue!V$rn=`"Q`",`"Q`",IF(Revenue!V$rn=`"A`",`"A`",`"M`"))&amp;IF(Revenue!P$rn=`"Y`",`"Y`",`"N`")"
    })
    if ($cRevH -ne 100) { throw "Expected 100 Calc revenue H formulas, got $cRevH" }

    # 5c. Calc!K..IP for Land Tax & Council Rates (rows 1062:1065, 24 shared masters)
    $cHoldAuto = 0
    $calcRaw = [regex]::Replace($calcRaw, '\$E1062/12\*([A-Z]+)\$1745\*IF\(RIGHT\(\$H1062,1\)="Y",\1\$1870,1\)', {
        param($m)
        $script:cHoldAuto++
        $col = $m.Groups[1].Value
        return "`$E1062*$col`$1745*IF(LEFT(`$H1062,1)=`"A`",IF(MOD($col`$3-`$F1062,12)=0,1,0),IF(LEFT(`$H1062,1)=`"Q`",IF(MOD($col`$3-`$F1062,3)=0,1/4,0),1/12))*IF(RIGHT(`$H1062,1)=`"Y`",$col`$1870,1)"
    })
    if ($cHoldAuto -ne 24) { throw "Expected 24 Calc Land Tax/Rates formulas, got $cHoldAuto" }

    # 5d. Calc!K..IP for standard cost rows + User Holding 1066:1091 (13,872 formulas)
    $cCostK = 0
    $cHoldUserDs = 0
    $costKPat = 'IF\(AND\(([A-Z]+)\$3&gt;=\$F(\d+),\1\$3&lt;\$F\2\+\$G\2\),\$E\2\*IF\(LEFT\(\$H\2,1\)="Y",\(COS\(PI\(\)\*\(\1\$3-\$F\2\)/\$G\2\)-COS\(PI\(\)\*\(\1\$3-\$F\2\+1\)/\$G\2\)\)/2,1/\$G\2\)\*IF\(RIGHT\(\$H\2,1\)="Y",\1\$(\d+),1\),0\)'
    $calcRaw = [regex]::Replace($calcRaw, $costKPat, {
        param($m)
        $script:cCostK++
        $col = $m.Groups[1].Value
        $rnStr = $m.Groups[2].Value
        $rn = [int]$rnStr
        $escRow = $m.Groups[3].Value
        $wt = "IF(LEFT(`$H$rnStr,1)=`"S`",(COS(PI()*($col`$3-`$F$rnStr)/`$G$rnStr)-COS(PI()*($col`$3-`$F$rnStr+1)/`$G$rnStr))/2,IF(LEFT(`$H$rnStr,1)=`"Q`",IF(MOD($col`$3-`$F$rnStr,3)=0,1/(INT((`$G$rnStr-1)/3)+1),0),IF(LEFT(`$H$rnStr,1)=`"A`",IF(MOD($col`$3-`$F$rnStr,12)=0,1/(INT((`$G$rnStr-1)/12)+1),0),1/`$G$rnStr)))"
        $std = "IF(AND($col`$3&gt;=`$F$rnStr,$col`$3&lt;`$F$rnStr+`$G$rnStr),`$E$rnStr*$wt*IF(RIGHT(`$H$rnStr,1)=`"Y`",$col`$$escRow,1),0)"
        if ($rn -ge 1066 -and $rn -le 1091) {
            $script:cHoldUserDs++
            return "IF(LEFT(`$H$rnStr,1)=`"D`",`$E$rnStr/12*$col`$1745*IF(RIGHT(`$H$rnStr,1)=`"Y`",$col`$$escRow,1),$std)"
        }
        return $std
    })
    if ($cCostK -ne 13872) { throw "Expected 13872 Calc cost K formulas, got $cCostK" }

    # 5e. Calc!K..IP for Contingency (row 1164, 4 shared masters)
    $cContK = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(Cont_S="Y",\(COS\(PI\(\)\*\(([A-Z]+)\$3-Cont_St\)/Cont_Sp\)-COS\(PI\(\)\*\(\1\$3-Cont_St\+1\)/Cont_Sp\)\)/2,1/Cont_Sp\)', {
        param($m)
        $script:cContK++
        $col = $m.Groups[1].Value
        return "IF(OR(Cont_S=`"Y`",Cont_S=`"S`"),(COS(PI()*($col`$3-Cont_St)/Cont_Sp)-COS(PI()*($col`$3-Cont_St+1)/Cont_Sp))/2,IF(Cont_S=`"Q`",IF(MOD($col`$3-Cont_St,3)=0,1/(INT((Cont_Sp-1)/3)+1),0),IF(Cont_S=`"A`",IF(MOD($col`$3-Cont_St,12)=0,1/(INT((Cont_Sp-1)/12)+1),0),1/Cont_Sp)))"
    })
    if ($cContK -ne 4) { throw "Expected 4 Calc contingency K formulas, got $cContK" }

    # 5f. Calc!K..IP for 100 Revenue rows (24,000 formulas)
    $cRevK = 0
    $revKPat = 'IF\(\$G(\d+)=1,1,IF\(([A-Z]+)\$3=\$F\1,IF\(ISNUMBER\(Revenue!\$O\$(\d+)\),Revenue!\$O\$\3,1/\$G\1\),\(1-IF\(ISNUMBER\(Revenue!\$O\$\3\),Revenue!\$O\$\3,1/\$G\1\)\)/\(\$G\1-1\)\)\)'
    $calcRaw = [regex]::Replace($calcRaw, $revKPat, {
        param($m)
        $script:cRevK++
        $r = $m.Groups[1].Value
        $c = $m.Groups[2].Value
        $revR = $m.Groups[3].Value
        $orig = $m.Value
        $oRef = "Revenue!`$O`$$revR"
        $nQ = "INT((`$G$r-1)/3)"
        $nA = "INT((`$G$r-1)/12)"
        $qBody = "IF(MOD($c`$3-`$F$r,3)=0,IF($nQ=0,1,IF($c`$3=`$F$r,IF(ISNUMBER($oRef),$oRef,1/($nQ+1)),(1-IF(ISNUMBER($oRef),$oRef,1/($nQ+1)))/$nQ)),0)"
        $aBody = "IF(MOD($c`$3-`$F$r,12)=0,IF($nA=0,1,IF($c`$3=`$F$r,IF(ISNUMBER($oRef),$oRef,1/($nA+1)),(1-IF(ISNUMBER($oRef),$oRef,1/($nA+1)))/$nA)),0)"
        return "IF(LEFT(`$H$r,1)=`"A`",$aBody,IF(LEFT(`$H$r,1)=`"Q`",$qBody,$orig))"
    })
    if ($cRevK -ne 24000) { throw "Expected 24000 Calc revenue K formulas, got $cRevK" }

    $calcBytes = $Utf8NoBom.GetBytes($calcRaw)
    Assert-XmlWellFormed $calcBytes "Calc"
    Write-Host "  [5/5] Calc: costH=$cCostH revH=$cRevH holdAuto=$cHoldAuto costK=$cCostK (holdUserDS=$cHoldUserDs) contK=$cContK revK=$cRevK"

    $patched = @{
        "xl/sharedStrings.xml"        = To-XmlBytes $sstDoc
        $sheetPaths["Costs"]          = To-XmlBytes $costsDoc
        $sheetPaths["Standard Fees"]  = To-XmlBytes $sfDoc
        $sheetPaths["Revenue"]        = To-XmlBytes $revDoc
        $sheetPaths["Calc"]           = $calcBytes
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
