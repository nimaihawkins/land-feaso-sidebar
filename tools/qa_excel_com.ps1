param(
  [Parameter(Mandatory=$true)][string]$XlsxPath,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [string]$SampleJsonPath = "",
  [string[]]$Sheets = @(
    "User Guide","Summary","Setup","Costs","Revenue","Lots",
    "Standard Fees","Critical Path","Loans","GL Codes","JV Waterfall","Cashflow",
    "Chart","Gantt","Stage Summary","Sensitivity","Actuals","Cost Report"
  ),
  [switch]$SkipRenders
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ERR_CODES = @{
  -2146826288 = "#NULL!"
  -2146826281 = "#DIV/0!"
  -2146826273 = "#VALUE!"
  -2146826265 = "#REF!"
  -2146826259 = "#NAME?"
  -2146826252 = "#NUM!"
  -2146826246 = "#N/A"
  -2146826245 = "#GETTING_DATA"
  -2146826243 = "#SPILL!"
  -2146826238 = "#CALC!"
}

function Idx-ToCol([int]$idx) {
  $out = ""
  $n = $idx
  while ($n -gt 0) {
    $rem = [int](($n - 1) % 26)
    $out = [char]([int](65 + $rem)) + $out
    $n = [int][math]::Floor(($n - 1) / 26)
  }
  return $out
}

function Wait-ExcelCalc($excel, [int]$timeoutSec = 120) {
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt $timeoutSec) {
    if ($excel.CalculationState -eq 0) { return }
    Start-Sleep -Milliseconds 100
  }
  throw "Excel calculation did not finish within ${timeoutSec}s"
}

function Scan-WorkbookErrors($wb) {
  $allErrs = New-Object System.Collections.Generic.List[string]
  $totalCells = 0
  foreach ($ws in $wb.Worksheets) {
    $sname = $ws.Name
    $ur = $ws.UsedRange
    $r0 = [int]$ur.Row
    $c0 = [int]$ur.Column
    $rows = [int]$ur.Rows.Count
    $cols = [int]$ur.Columns.Count
    # Guard huge blank tails by reading in row chunks if needed
    $vals = $ur.Value2
    if ($null -eq $vals) { continue }
    $sheetErrs = 0
    if ($vals -isnot [System.Array]) {
      $totalCells++
      if ($vals -is [int] -and $ERR_CODES.ContainsKey($vals)) {
        $allErrs.Add("${sname}!$(Idx-ToCol $c0)$r0 = $($ERR_CODES[$vals])")
      }
      continue
    }
    $rLo = $vals.GetLowerBound(0); $rHi = $vals.GetUpperBound(0)
    $cLo = $vals.GetLowerBound(1); $cHi = $vals.GetUpperBound(1)
    for ($r = $rLo; $r -le $rHi; $r++) {
      for ($c = $cLo; $c -le $cHi; $c++) {
        $totalCells++
        $v = $vals.GetValue($r, $c)
        if ($v -is [int] -and $ERR_CODES.ContainsKey($v)) {
          $sheetErrs++
          if ($sheetErrs -le 15) {
            $er = $r0 + ($r - $rLo)
            $ec = $c0 + ($c - $cLo)
            $addr = "$(Idx-ToCol $ec)$er"
            $f = ""
            try { $f = [string]$ws.Cells.Item($er, $ec).Formula } catch {}
            $allErrs.Add("${sname}!${addr} = $($ERR_CODES[$v]) | formula: $f")
          }
        }
      }
    }
    if ($sheetErrs -gt 15) {
      $allErrs.Add("${sname}: ... ($sheetErrs total error cells)")
    }
  }
  return @{ TotalCells = $totalCells; Errors = $allErrs }
}

function Export-RangePng($excel, $ws, [string]$rangeAddr, [string]$outPath) {
  $rng = $ws.Range($rangeAddr)
  $ws.Activate() | Out-Null
  $wasProt = [bool]$ws.ProtectContents
  if ($wasProt) { try { $ws.Unprotect() } catch {} }
  $oldGrid = $false
  try {
    $oldGrid = $excel.ActiveWindow.DisplayGridlines
    $excel.ActiveWindow.DisplayGridlines = $false
  } catch {}
  $co = $null
  try {
    # xlScreen=1, xlBitmap=2
    $ok = $false
    for ($try = 0; $try -lt 5; $try++) {
      try {
        $rng.CopyPicture(1, 2) | Out-Null
        $w = [math]::Max(120, [math]::Min(2400, [double]$rng.Width))
        $h = [math]::Max(80, [math]::Min(1800, [double]$rng.Height))
        $co = $ws.ChartObjects().Add(0, 0, $w, $h)
        $co.Activate() | Out-Null
        Start-Sleep -Milliseconds 120
        $co.Chart.Paste() | Out-Null
        Start-Sleep -Milliseconds 80
        $co.Chart.Export($outPath, "PNG") | Out-Null
        $ok = $true
        break
      } catch {
        if ($null -ne $co) { try { $co.Delete() } catch {}; $co = $null }
        Start-Sleep -Milliseconds 250
      }
    }
    if (-not $ok) { throw "CopyPicture/Export failed after 5 retries for $($ws.Name)!$rangeAddr" }
  } finally {
    if ($null -ne $co) { try { $co.Delete() } catch {} }
    try { $excel.ActiveWindow.DisplayGridlines = $oldGrid } catch {}
    if ($wasProt) { try { $ws.Protect("", $false, $true, $false) } catch {} }
  }
}

function Get-CaptureSpecs([string]$sheetName) {
  switch ($sheetName) {
    "User Guide"    { return @("User_Guide|B1:M42") }
    "Summary"       { return @("Summary_Top|B1:L52", "Summary_Bot|B53:L92") }
    "Setup"         { return @("Setup_Top|B1:Q20", "Setup_Stages|B19:N38") }
    "Costs"         { return @("Costs_Land|B1:U48", "Costs_Prof|B248:U282", "Costs_Civil|B561:U592", "Costs_MktHold|B1175:U1225") }
    "Revenue"       { return @("Revenue|B1:X32") }
    "Lots"          { return @("Lots|B1:L34") }
    "Standard Fees" { return @("Standard_Fees|B1:K38") }
    "Critical Path" { return @("Critical_Path_Top|B1:U38", "Critical_Path_Stg|B39:U60") }
    "Loans"         { return @("Loans_Top|B1:U36", "Loans_Fees|B37:R62") }
    "GL Codes"      { return @("GL_Codes|B1:J40") }
    "JV Waterfall"  { return @("JV_Waterfall_Top|B1:H35") }
    "Cashflow"      { return @("Cashflow_Top|B1:T38", "Cashflow_Mid|B135:T172", "Cashflow_Fund|B758:T795", "Cashflow_Stages|B453:T485") }
    "Chart"         { return @("Chart|A1:T38") }
    "Gantt"         { return @("Gantt|B1:Z36") }
    "Stage Summary" { return @("Stage_Summary|B1:P42") }
    "Sensitivity"   { return @("Sensitivity|B1:O40") }
    "Actuals"       { return @("Actuals|B1:L32") }
    "Cost Report"   { return @("Cost_Report|B1:L40") }
    default         { return @("$($sheetName.Replace(' ', '_'))|A1:N35") }
  }
}

function Safe-Val($ws, [string]$addr) {
  try {
    $v = $ws.Range($addr).Value2
    if ($null -eq $v) { return "" }
    return [string]$v
  } catch { return "<err>" }
}

if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
$fullXlsx = (Resolve-Path $XlsxPath).Path
$fullOut = (Resolve-Path $OutDir).Path

$tmpCopy = Join-Path $env:TEMP ("xfeaso_qa_" + [guid]::NewGuid().ToString("N") + ".xlsx")
$tmpPop = Join-Path $env:TEMP ("xfeaso_qapop_" + [guid]::NewGuid().ToString("N") + ".xlsx")

# Safe copy using FileShare.ReadWrite in case workbook is open in user's Excel
$inFs = New-Object System.IO.FileStream($fullXlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
$outFs = New-Object System.IO.FileStream($tmpCopy, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$inFs.CopyTo($outFs); $outFs.Close(); $inFs.Close()

$excel = $null
$wb = $null
$report = New-Object System.Text.StringBuilder
[void]$report.AppendLine("# Excel COM QA & Visual Render Report")
[void]$report.AppendLine("")
[void]$report.AppendLine("- **Source Workbook:** ``$fullXlsx``")

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false
  $excel.AskToUpdateLinks = $false
  $excel.EnableEvents = $false

  # ---- STEP A: Blank Template Recalc & Error Scan ----
  $wb = $excel.Workbooks.Open($tmpCopy, 0, $false)
  $excel.Calculation = -4105 # xlCalculationAutomatic
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  $excel.CalculateFullRebuild()
  Wait-ExcelCalc $excel 120
  $sw.Stop()
  $blankCalcMs = [int]$sw.ElapsedMilliseconds

  $scan = Scan-WorkbookErrors $wb
  $wsSum = $wb.Worksheets.Item("Summary")
  $wsSet = $wb.Worksheets.Item("Setup")
  $wsRlv = $wb.Worksheets.Item("RLV")
  $wsC = $wb.Worksheets.Item("Costs")

  [void]$report.AppendLine("")
  [void]$report.AppendLine("## 1. Blank Template Recalc")
  [void]$report.AppendLine("- **Template Version (`Costs!V1`):** $(Safe-Val $wsC 'V1')")
  [void]$report.AppendLine("- **Full Rebuild Calc:** ${blankCalcMs}ms")
  [void]$report.AppendLine("- **Cells Scanned:** $($scan.TotalCells)")
  [void]$report.AppendLine("- **Formula Errors:** $($scan.Errors.Count)")
  [void]$report.AppendLine("- **Model Health (`Setup!L1`):** $(Safe-Val $wsSet 'L1')")
  $tvStr = [string](Safe-Val $wsC 'V1')
  $tvNum = 0; if ($tvStr -match '(\d+)') { $tvNum = [int]$Matches[1] }
  $tcCell = if ($tvNum -ge 45) { 'H40' } else { 'H38' }
  $npCell = if ($tvNum -ge 45) { 'H43' } else { 'H41' }
  $dmCell = if ($tvNum -ge 45) { 'H44' } else { 'H42' }
  $irCell = if ($tvNum -ge 45) { 'H46' } else { 'H44' }
  [void]$report.AppendLine("- **Summary KPIs:** NRV=$(Safe-Val $wsSum 'H24') | Costs=$(Safe-Val $wsSum $tcCell) | NetProfit=$(Safe-Val $wsSum $npCell) | Margin=$(Safe-Val $wsSum $dmCell) | IRR=$(Safe-Val $wsSum $irCell) | RLV=$(Safe-Val $wsRlv 'E14')")
  if ($scan.Errors.Count -gt 0) {
    [void]$report.AppendLine("")
    [void]$report.AppendLine("### Blank Template Error Details")
    foreach ($e in $scan.Errors) { [void]$report.AppendLine("- $e") }
  }

  # ---- STEP B: Export PNG Renders for All Requested Sheets ----
  if (-not $SkipRenders) {
    $excel.ScreenUpdating = $true
    $rendered = New-Object System.Collections.Generic.List[string]
    $renderFail = New-Object System.Collections.Generic.List[string]
    foreach ($sn in $Sheets) {
      $ws = $null
      try { $ws = $wb.Worksheets.Item($sn) } catch { continue }
      $origVis = [int]$ws.Visible
      $isChartSheet = ($ws.Type -ne -4167) # xlWorksheet=-4167
      if ($isChartSheet) {
        $renderFail.Add("$sn skipped (Chart sheet)")
        continue
      }
      if ($origVis -ne -1) { $ws.Visible = -1 }
      foreach ($specStr in (Get-CaptureSpecs $sn)) {
        $parts = $specStr -split '\|', 2
        $label = $parts[0]
        $addr = $parts[1]
        $pngPath = Join-Path $fullOut "$label.png"
        try {
          Export-RangePng $excel $ws $addr $pngPath
          $rendered.Add("$label.png ($sn!$addr)")
        } catch {
          $renderFail.Add("$label ($sn!$addr): $($_.Exception.Message)")
        }
      }
      if ($origVis -ne -1) { try { $ws.Visible = $origVis } catch {} }
    }
    $excel.ScreenUpdating = $false
    [void]$report.AppendLine("")
    [void]$report.AppendLine("## 2. PNG Renders Exported ($($rendered.Count))")
    foreach ($r in $rendered) { [void]$report.AppendLine("- $r") }
    if ($renderFail.Count -gt 0) {
      [void]$report.AppendLine("")
      [void]$report.AppendLine("### Render Failures ($($renderFail.Count))")
      foreach ($rf in $renderFail) { [void]$report.AppendLine("- $rf") }
    }
  }

  $wb.Close($false)
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
  $wb = $null

  # ---- STEP C: Stress Test with Populated Kagaru Deal + Edge Cases ----
  if ($SampleJsonPath -and (Test-Path $SampleJsonPath)) {
    Copy-Item $tmpCopy $tmpPop -Force
    $deal = Get-Content $SampleJsonPath -Raw | ConvertFrom-Json
    $wb = $excel.Workbooks.Open($tmpPop, 0, $false)

    $wsSet = $wb.Worksheets.Item("Setup")
    $wsC = $wb.Worksheets.Item("Costs")
    $wsR = $wb.Worksheets.Item("Revenue")
    $wsLo = $wb.Worksheets.Item("Lots")
    $wsCP = $wb.Worksheets.Item("Critical Path")
    $wsLn = $wb.Worksheets.Item("Loans")
    $wsCF = $wb.Worksheets.Item("Cashflow")
    $wsSum = $wb.Worksheets.Item("Summary")

    # Unprotect sheets we write to
    foreach ($u in @($wsSet,$wsC,$wsR,$wsLo,$wsCP,$wsLn,$wsCF)) {
      try { if ($u.ProtectContents) { $u.Unprotect() } } catch {}
    }

    $excel.Calculation = -4135 # xlCalculationManual

    # Populate Setup basics + 12 stages (incl. 1 zero-lot stage test later)
    $wsSet.Range("C5").Value2 = [string]$deal.setup.project_name
    $wsSet.Range("C7").Value2 = [string]$deal.setup.state
    $wsSet.Range("C14").Value2 = 120.0
    $wsSet.Range("C15").Value2 = 64.35
    $wsSet.Range("C17").Value2 = 240
    $wsSet.Range("C18").Value2 = "FEASIBILITY"
    $wsSet.Range("H20").Value2 = [int]$deal.setup.num_stages
    for ($i = 0; $i -lt $deal.setup.stages.Count; $i++) {
      $st = $deal.setup.stages[$i]
      $rn = 22 + $i
      $wsSet.Range("H$rn").Value2 = [string]$st.name
      $wsSet.Range("L$rn").Value2 = [double]$st.lots
    }

    # Populate Land Price, Tranche 1, Balance month & active Prof/Civil cost lines
    $tplTag = Safe-Val $wsC "V1"
    $isV39Pop = $false
    if ($tplTag -match '^v(\d+)$') { $isV39Pop = ([int]$Matches[1] -ge 39) }
    $psCol = if ($isV39Pop) { "K" } else { "J" }
    $stCol = if ($isV39Pop) { "M" } else { "L" }
    $spCol = if ($isV39Pop) { "N" } else { "M" }
    $esCol = if ($isV39Pop) { "R" } else { "Q" }
    $wsC.Range("C4").Value2 = [double]$deal.costs.land_price_inc_gst
    $wsC.Range("E11").Value2 = "Deposit"
    $wsC.Range("F11").Value2 = 0.1
    $wsC.Range("H11").Value2 = 2
    $wsC.Range("H31").Value2 = 12
    for ($i = 0; $i -lt $deal.setup.stages.Count; $i++) {
      $rn = 7 + $i
      $wsR.Range("G$rn").Value2 = 420000 + ($i * 5000)
      $wsR.Range("F$rn").Value2 = 450
      $wsR.Range("$psCol$rn").Value2 = 12 + ($i * 6)
      $wsR.Range("$stCol$rn").Value2 = 24 + ($i * 6)
      $wsR.Range("$spCol$rn").Value2 = 6
      $wsR.Range("$esCol$rn").Value2 = "S"
    }

    # Populate Professional Fee (row 260) & Civil & Landscaping (row 567) + Loans Nil-security edge case
    $wsC.Range("D260").Value2 = "Test Civil Engineer"
    $wsC.Range("E260").Value2 = "Lot"
    $wsC.Range("G260").Value2 = 3500
    $wsC.Range("I260").Value2 = 6
    $wsC.Range("J260").Value2 = 12
    $wsC.Range("K260").Value2 = "S"
    $wsC.Range("L260").Value2 = "R"
    $wsC.Range("D567").Value2 = "Test Civil Subdivision Works"
    $wsC.Range("E567").Value2 = "Lot"
    $wsC.Range("G567").Value2 = 95000
    $wsC.Range("I567").Value2 = 12
    $wsC.Range("J567").Value2 = 24
    $wsC.Range("K567").Value2 = "S"
    $wsC.Range("L567").Value2 = "R"

    $wsLn.Range("E14").Value2 = "Nil (unsecured)"
    $wsLn.Range("F14").Value2 = "Fixed amount"
    $wsLn.Range("S14").Value2 = 25000000

    $excel.Calculation = -4105 # Auto
    $sw2 = [System.Diagnostics.Stopwatch]::StartNew()
    $excel.CalculateFullRebuild()
    Wait-ExcelCalc $excel 120
    $sw2.Stop()

    $popScan = Scan-WorkbookErrors $wb
    [void]$report.AppendLine("")
    [void]$report.AppendLine("## 3. Populated Deal Stress Test (12 Stages + Nil Security)")
    [void]$report.AppendLine("- **Full Rebuild Calc:** $([int]$sw2.ElapsedMilliseconds)ms")
    [void]$report.AppendLine("- **Cells Scanned:** $($popScan.TotalCells)")
    [void]$report.AppendLine("- **Formula Errors:** $($popScan.Errors.Count)")
    [void]$report.AppendLine("- **Model Health (`Setup!L1`):** $(Safe-Val $wsSet 'L1')")
    [void]$report.AppendLine("- **Summary KPIs:** NRV=$(Safe-Val $wsSum 'H24') | Costs=$(Safe-Val $wsSum $tcCell) | NetProfit=$(Safe-Val $wsSum $npCell) | Margin=$(Safe-Val $wsSum $dmCell) | IRR=$(Safe-Val $wsSum $irCell)")
    if ($popScan.Errors.Count -gt 0) {
      [void]$report.AppendLine("### Populated Deal Errors")
      foreach ($e in $popScan.Errors) { [void]$report.AppendLine("- $e") }
    }

    # Test Case 2: Zero-lot stage (Stage 12 -> 0 lots) + Complex Escalation + Detailed CP
    $wsSet.Range("L33").Value2 = 0
    $wsSet.Range("L4").Value2 = "Complex"
    $wsCP.Range("G17").Value2 = "Detailed"
    $excel.CalculateFullRebuild()
    Wait-ExcelCalc $excel 120
    $edgeScan = Scan-WorkbookErrors $wb
    [void]$report.AppendLine("")
    [void]$report.AppendLine("## 4. Edge-Case Test (Zero-Lot Stage + Complex Escalation + Detailed CP)")
    [void]$report.AppendLine("- **Formula Errors:** $($edgeScan.Errors.Count)")
    if ($edgeScan.Errors.Count -gt 0) {
      foreach ($e in $edgeScan.Errors) { [void]$report.AppendLine("- $e") }
    }

    # Test Case 3: Stage Rename Propagation Audit (rename Stage 1 via Setup!H22 while Lots!B10 holds old name)
    $oldStgName = [string](Safe-Val $wsSet "H22")
    $wsLo = $wb.Worksheets.Item("Lots")
    $wsLo.Range("B10").Value = $oldStgName
    $wsLo.Range("E10").Value = 450
    $wsLo.Range("G10").Value = 420000
    $wsLo.Range("J10").Value = "Unsold"
    $wsSet.Range("H22").Value = "Renamed Stage 1"
    $excel.CalculateFullRebuild()
    Wait-ExcelCalc $excel 120
    $lotValAfter = Safe-Val $wsLo "B10"
    $listsAc4After = Safe-Val ($wb.Worksheets.Item("Lists")) "AC4"
    $tieTestNote = "After renaming Setup!H22 '$oldStgName' -> 'Renamed Stage 1': Lists!AC4='$listsAc4After', Lots!B10='$lotValAfter' (STATIC literal - drops out when Revenue is tied to Lots unless sidebar cascades!)"
    [void]$report.AppendLine("")
    [void]$report.AppendLine("## 5. Stage Rename Audit (No Sidebar)")
    [void]$report.AppendLine("- $tieTestNote")

    # Restore Stage 1 name and export populated screenshots
    $wsSet.Range("H22").Value = $oldStgName
    $wsSet.Range("L33").Value = 50
    $wsSet.Range("L4").Value = "Simple"
    $wsCP.Range("G17").Value = "Basic"
    $excel.CalculateFullRebuild()
    Wait-ExcelCalc $excel 120

    if (-not $SkipRenders) {
      $excel.ScreenUpdating = $true
      foreach ($pSpec in @(
        @("Summary_Populated", "Summary", "B1:L52"),
        @("Revenue_Populated", "Revenue", "B1:X22"),
        @("Cashflow_Populated", "Cashflow", "B1:T36"),
        @("Cashflow_Stages_Populated", "Cashflow", "B453:T485")
      )) {
        try {
          Export-RangePng $excel $wb.Worksheets.Item($pSpec[1]) $pSpec[2] (Join-Path $fullOut "$($pSpec[0]).png")
        } catch {}
      }
      $excel.ScreenUpdating = $false
    }

    # Step C error logging
    $wb.Close($false)
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
    $wb = $null
  }
} catch {
  $ln = $_.InvocationInfo.ScriptLineNumber
  $lineTxt = $_.InvocationInfo.Line.Trim()
  Write-Error "qa_excel_com failed at line ${ln}: $($_.Exception.Message) | Line: $lineTxt"
  throw
} finally {
  if ($null -ne $wb) {
    try { $wb.Close($false) } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
  }
  if ($null -ne $excel) {
    try { $excel.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  Remove-Item $tmpCopy -Force -ErrorAction SilentlyContinue
  Remove-Item $tmpPop -Force -ErrorAction SilentlyContinue
}

$repPath = Join-Path $fullOut "qa_excel_report.md"
[System.IO.File]::WriteAllText($repPath, $report.ToString())
Write-Output $report.ToString()
