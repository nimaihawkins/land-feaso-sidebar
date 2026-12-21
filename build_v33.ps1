# Build AU_Land_Feaso_Template_v33.xlsx from AU_Land_Feaso_Template_v32.xlsx (25 sheets).
# Surgical OOXML ZIP patcher (NEVER uses openpyxl; pure ASCII script).
#
# Enhancements:
#   1. Costs!V1 = "v33" hidden version marker for Sidebar v0.18 detection.
#   2. Unified Escalate (N/S/R) dropdown across Costs Col L, Standard Fees Col H, Revenue Col Q:
#        - N = No escalation (1.0)
#        - S = Escalate to Start then lock (Costs: start month; Revenue: pre-sale or settle start)
#        - R = Escalate Running through cashflow span (Costs & Revenue)
#        - Legacy "Y" backwards-compatible: Costs Y->R, Revenue Y->S.
#   3. Calc formulas upgraded across all 1,326 cost/bond H, 100 rev H, 13,968 cost K..IP,
#      and 24,000 rev K..IP cells.
#   4. Over-240m Red Warning conditional formatting (dxfId=80) on Costs Col N & Revenue Col N.

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Xml.Linq

$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v32.xlsx"
$DstXlsx = Join-Path $RepoRoot "template\AU_Land_Feaso_Template_v33.xlsx"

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

function Set-SharedStringCell([System.Xml.Linq.XElement]$sd, [string]$col, [int]$rowNum, [int]$ssIdx) {
    $rowEl = $sd.Elements($NsM + "row") | Where-Object { [int]$_.Attribute("r").Value -eq $rowNum } | Select-Object -First 1
    if ($null -eq $rowEl) { throw "Row $rowNum not found" }
    $ref = "$col$rowNum"
    $c = $rowEl.Elements($NsM + "c") | Where-Object { $_.Attribute("r").Value -eq $ref } | Select-Object -First 1
    if ($null -eq $c) {
        $c = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("c"), (New-Object System.Xml.Linq.XAttribute("r", $ref)))
        $tIdx = Col-ToNum $col
        $after = $rowEl.Elements($NsM + "c") | Where-Object { (Col-ToNum ($_.Attribute("r").Value -replace '\d+', '')) -gt $tIdx } | Select-Object -First 1
        if ($null -ne $after) { $after.AddBeforeSelf($c) } else { $rowEl.Add($c) }
    }
    $c.RemoveNodes()
    $c.SetAttributeValue("t", "s")
    $c.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("v"), [string]$ssIdx)))
}

function New-ListDataValidation([string]$sqref, [string]$formula1) {
    $dv = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("dataValidation"))
    $dv.SetAttributeValue("type", "list")
    $dv.SetAttributeValue("allowBlank", "1")
    $dv.SetAttributeValue("showInputMessage", "1")
    $dv.SetAttributeValue("showErrorMessage", "1")
    $dv.SetAttributeValue("sqref", $sqref)
    $dv.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula1"), $formula1)))
    return $dv
}

function Add-RedCf([System.Xml.Linq.XElement]$wsRoot, [string]$sqref, [string]$formula, [ref]$prioRef) {
    $prioRef.Value++
    $cf = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("conditionalFormatting"))
    $cf.SetAttributeValue("sqref", $sqref)
    $cr = New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("cfRule"))
    $cr.SetAttributeValue("type", "expression")
    $cr.SetAttributeValue("dxfId", "80")
    $cr.SetAttributeValue("priority", [string]$prioRef.Value)
    $cr.Add((New-Object System.Xml.Linq.XElement -ArgumentList @($NsM.GetName("formula"), $formula)))
    $cf.Add($cr)
    $wsRoot.Add($cf)
}

Write-Host "Opening source template: $SrcXlsx"
$fsIn = [System.IO.File]::Open($SrcXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$zin = New-Object System.IO.Compression.ZipArchive($fsIn, [System.IO.Compression.ZipArchiveMode]::Read)

try {
    $wbDoc   = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/workbook.xml"))
    $relsDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/_rels/workbook.xml.rels"))
    $sstDoc  = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin "xl/sharedStrings.xml"))

    $relMap = @{}
    foreach ($rel in $relsDoc.Root.Elements()) { $relMap[$rel.Attribute("Id").Value] = $rel.Attribute("Target").Value.TrimStart("/") }
    $sheetPaths = @{}
    foreach ($sh in $wbDoc.Descendants($NsM + "sheet")) { $sheetPaths[$sh.Attribute("name").Value] = "xl/" + $relMap[$sh.Attribute($NsR + "id").Value] }

    # 1. sharedStrings
    $idxV33    = Ensure-SharedString $sstDoc "v33"
    $idxEscHdr = Ensure-SharedString $sstDoc "Escalate (N/S/R)"
    Write-Host "  [1/5] sharedStrings.xml: v33=$idxV33 EscHdr=$idxEscHdr (unique=$($sstDoc.Root.Attribute('uniqueCount').Value))"

    # 2. Costs
    $coDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Costs"]))
    $coSd = $coDoc.Root.Element($NsM + "sheetData")
    Set-SharedStringCell $coSd "V" 1 $idxV33

    foreach ($rn in @(127, 151, 163, 175, 187, 199, 211, 223, 235, 252, 259, 566, 873, 1179, 1215)) {
        Set-SharedStringCell $coSd "L" $rn $idxEscHdr
    }

    $coDvs = $coDoc.Root.Element($NsM + "dataValidations")
    foreach ($dv in @($coDvs.Elements($NsM + "dataValidation"))) {
        $f1 = $dv.Element($NsM + "formula1")
        if ($null -ne $f1 -and $f1.Value -eq "L_YN") {
            $tokens = $dv.Attribute("sqref").Value.Split(" ", [System.StringSplitOptions]::RemoveEmptyEntries)
            $kept = New-Object System.Collections.Generic.List[string]
            foreach ($tok in $tokens) {
                if ($tok -match '^L(\d+):M(\d+)$' -and [int]$Matches[1] -lt 1254) {
                    $kept.Add("M$($Matches[1]):M$($Matches[2])")
                } elseif ($tok -match '^L(\d+)(:L(\d+))?$' -and [int]$Matches[1] -lt 1254) {
                    # Moved to N,S,R DV below
                } else {
                    $kept.Add($tok)
                }
            }
            if ($kept.Count -gt 0) { $dv.SetAttributeValue("sqref", ($kept -join " ")) }
            else { $dv.Remove() }
        }
    }
    $coEscSqref = "L130:L147 L154:L159 L166:L171 L178:L183 L190:L195 L202:L207 L214:L219 L226:L231 L238:L243 L253 L260:L559 L567:L866 L874:L1173 L1180:L1209 L1216:L1245"
    $coDvs.Add((New-ListDataValidation $coEscSqref '"N,S,R"'))
    # Ensure Bonds Col L (L1254:L1553) has L_YN dropdown matching its Escalate (Y/N) header
    $coLynDvs = @($coDvs.Elements($NsM + "dataValidation") | Where-Object { $e = $_.Element($NsM + "formula1"); $null -ne $e -and $e.Value -eq "L_YN" })
    if ($coLynDvs.Count -gt 0 -and $coLynDvs[-1].Attribute("sqref").Value -notmatch 'L1254:L1553') {
        $coLynDvs[-1].SetAttributeValue("sqref", $coLynDvs[-1].Attribute("sqref").Value + " L1254:L1553")
    }
    $coDvs.SetAttributeValue("count", [string](@($coDvs.Elements($NsM + "dataValidation")).Count))

    # Over-240m Red Warning CFs on Costs Col N
    $coMaxPrio = 0
    foreach ($cf in $coDoc.Root.Elements($NsM + "conditionalFormatting")) {
        foreach ($rule in $cf.Elements($NsM + "cfRule")) {
            $p = [int]$rule.Attribute("priority").Value
            if ($p -gt $coMaxPrio) { $coMaxPrio = $p }
        }
    }
    foreach ($blk in @(
        @("N130:N147", 130), @("N253", 253), @("N260:N559", 260), @("N567:N866", 567),
        @("N874:N1173", 874), @("N1180:N1209", 1180), @("N1216:N1245", 1216), @("N1254:N1553", 1254)
    )) {
        $r0 = $blk[1]
        Add-RedCf $coDoc.Root $blk[0] "AND(`$T$r0>=0,`$H$r0<>0,MAX(1,N(`$I$r0))+MAX(1,N(`$J$r0))-1>240)" ([ref]$coMaxPrio)
    }
    Sort-WorksheetChildren $coDoc.Root
    Write-Host "  [2/5] Costs: V1='v33', 15 L headers='Escalate (N/S/R)', DV count=$($coDvs.Attribute('count').Value), 8 over-240m CFs"

    # 3. Standard Fees
    $sfDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Standard Fees"]))
    $sfSd = $sfDoc.Root.Element($NsM + "sheetData")
    foreach ($rn in @(5, 59, 214, 268, 423, 477, 582, 615)) {
        Set-SharedStringCell $sfSd "H" $rn $idxEscHdr
    }
    $sfDvs = $sfDoc.Root.Element($NsM + "dataValidations")
    foreach ($dv in @($sfDvs.Elements($NsM + "dataValidation"))) {
        $f1 = $dv.Element($NsM + "formula1")
        if ($null -ne $f1 -and $f1.Value -eq "L_YN") {
            $tokens = $dv.Attribute("sqref").Value.Split(" ", [System.StringSplitOptions]::RemoveEmptyEntries)
            $kept = New-Object System.Collections.Generic.List[string]
            foreach ($tok in $tokens) {
                if ($tok -match '^H(\d+):H(\d+)$' -and [int]$Matches[1] -lt 651) {
                    # Moved to N,S,R DV
                } else {
                    $kept.Add($tok)
                }
            }
            $dv.SetAttributeValue("sqref", ($kept -join " "))
        }
    }
    $sfDvs.Add((New-ListDataValidation "H6:H55 H60:H209 H215:H264 H269:H418 H424:H473 H478:H577 H583:H610 H616:H645" '"N,S,R"'))
    $sfDvs.SetAttributeValue("count", [string](@($sfDvs.Elements($NsM + "dataValidation")).Count))
    Sort-WorksheetChildren $sfDoc.Root
    Write-Host "  [3/5] Standard Fees: 8 H headers='Escalate (N/S/R)', DV count=$($sfDvs.Attribute('count').Value)"

    # 4. Revenue
    $revDoc = [System.Xml.Linq.XDocument]::Parse((Read-ZipText $zin $sheetPaths["Revenue"]))
    $revSd = $revDoc.Root.Element($NsM + "sheetData")
    Set-SharedStringCell $revSd "Q" 6 $idxEscHdr
    Set-SharedStringCell $revSd "Q" 61 $idxEscHdr

    $revDvs = $revDoc.Root.Element($NsM + "dataValidations")
    $revDvs.Add((New-ListDataValidation "Q7:Q56 Q62:Q111" '"N,S,R"'))
    $revDvs.SetAttributeValue("count", [string](@($revDvs.Elements($NsM + "dataValidation")).Count))

    $rvMaxPrio = 0
    foreach ($cf in $revDoc.Root.Elements($NsM + "conditionalFormatting")) {
        foreach ($rule in $cf.Elements($NsM + "cfRule")) {
            $p = [int]$rule.Attribute("priority").Value
            if ($p -gt $rvMaxPrio) { $rvMaxPrio = $p }
        }
    }
    Add-RedCf $revDoc.Root "N7:N56" 'AND($D7="Y",N($L7)+MAX(1,N($M7))-1>240)' ([ref]$rvMaxPrio)
    Add-RedCf $revDoc.Root "N62:N111" 'AND($D62="Y",N($L62)+MAX(1,N($M62))-1>240)' ([ref]$rvMaxPrio)
    Sort-WorksheetChildren $revDoc.Root
    Write-Host "  [4/5] Revenue: Q6/Q61='Escalate (N/S/R)', DV count=$($revDvs.Attribute('count').Value), 2 over-240m CFs"

    # 5. Calc: upgrade Escalation N/S/R (legacy Y preserved: Costs Y->R, Rev Y->S)
    $calcRaw = Read-ZipText $zin $sheetPaths["Calc"]

    $cCostH = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(Costs!L(\d+)="Y","Y","N"\)', {
        param($m)
        $script:cCostH++
        $rn = $m.Groups[1].Value
        return "IF(Costs!L$rn=`"S`",`"S`",IF(OR(Costs!L$rn=`"Y`",Costs!L$rn=`"R`"),`"R`",`"N`"))"
    })
    if ($cCostH -ne 1326) { throw "Expected 1326 Calc cost H escalations, got $cCostH" }

    $cRevH = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(Revenue!Q(\d+)="Y","Y","N"\)', {
        param($m)
        $script:cRevH++
        $rn = $m.Groups[1].Value
        return "IF(Revenue!Q$rn=`"R`",`"R`",IF(OR(Revenue!Q$rn=`"Y`",Revenue!Q$rn=`"S`"),`"S`",`"N`"))"
    })
    if ($cRevH -ne 100) { throw "Expected 100 Calc rev H escalations, got $cRevH" }

    $cCostK = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(RIGHT\(\$H(\d+),1\)="Y",([A-Z]+)\$(\d+),1\)', {
        param($m)
        $script:cCostK++
        $rn = $m.Groups[1].Value
        $col = $m.Groups[2].Value
        $er = $m.Groups[3].Value
        return "IF(RIGHT(`$H$rn,1)=`"R`",$col`$$er,IF(RIGHT(`$H$rn,1)=`"S`",INDEX(`$K`$${er}:`$IP`$${er},1,MIN(240,MAX(1,`$F$rn))),1))"
    })
    if ($cCostK -ne 13968) { throw "Expected 13968 Calc cost K escalations, got $cCostK" }

    $cRevK = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(RIGHT\(\$H(\d+),1\)="Y",IF\(\$D\1&gt;0,INDEX\(\$K\$(\d+):\$IP\$\2,1,MIN\(([A-Z]+)\$3,\$D\1\)\),\3\$\2\),1\)', {
        param($m)
        $script:cRevK++
        $rn = $m.Groups[1].Value
        $er = $m.Groups[2].Value
        $col = $m.Groups[3].Value
        return "IF(RIGHT(`$H$rn,1)=`"R`",$col`$$er,IF(RIGHT(`$H$rn,1)=`"S`",INDEX(`$K`$${er}:`$IP`$${er},1,MIN(240,MAX(1,IF(`$D$rn&gt;0,`$D$rn,`$F$rn)))),1))"
    })
    if ($cRevK -ne 24000) { throw "Expected 24000 Calc rev K escalations, got $cRevK" }

    $cBondK = 0
    $calcRaw = [regex]::Replace($calcRaw, 'IF\(RIGHT\(\$H(\d+),1\)="Y",INDEX\(\$K\$1870:\$IP\$1870,1,MIN\(240,\$F\1\)\),1\)', {
        param($m)
        $script:cBondK++
        $rn = $m.Groups[1].Value
        return "IF(RIGHT(`$H$rn,1)&lt;&gt;`"N`",INDEX(`$K`$1870:`$IP`$1870,1,MIN(240,`$F$rn)),1)"
    })
    if ($cBondK -ne 720) { throw "Expected 720 Calc bond K escalations, got $cBondK" }

    $calcBytes = $Utf8NoBom.GetBytes($calcRaw)
    Assert-XmlWellFormed $calcBytes "Calc"
    Write-Host "  [5/5] Calc: costH=$cCostH revH=$cRevH costK=$cCostK revK=$cRevK bondK=$cBondK"

    $patched = @{
        "xl/sharedStrings.xml"       = To-XmlBytes $sstDoc
        $sheetPaths["Costs"]         = To-XmlBytes $coDoc
        $sheetPaths["Standard Fees"] = To-XmlBytes $sfDoc
        $sheetPaths["Revenue"]       = To-XmlBytes $revDoc
        $sheetPaths["Calc"]          = $calcBytes
    }
    foreach ($k in $patched.Keys) { Assert-XmlWellFormed $patched[$k] $k }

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
            } finally { $outStream.Close() }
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
