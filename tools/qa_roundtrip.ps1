param(
  [string]$BaselineXlsx = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v38.xlsx",
  [string]$CandidateXlsx = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v39.xlsx",
  [string]$DealJsonPath = "c:\Projects\land-feaso-sidebar\samples\Project_in_Kagaru_Deal.json"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Wait-Calc($excel, [int]$sec = 120) {
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt $sec) {
    if ($excel.CalculationState -eq 0) { return }
    Start-Sleep -Milliseconds 100
  }
  throw "Excel calc timed out"
}

function Copy-Safe([string]$src, [string]$dst) {
  $inFs = New-Object System.IO.FileStream($src, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  $outFs = New-Object System.IO.FileStream($dst, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
  $inFs.CopyTo($outFs); $outFs.Close(); $inFs.Close()
}

function Set-CalcMode($excel, [int]$mode) {
  for ($t = 0; $t -lt 30; $t++) {
    try { $excel.Calculation = $mode; return } catch { Start-Sleep -Milliseconds 300 }
  }
  $excel.Calculation = $mode
}

function Populate-Deal($wb, $deal, [bool]$isV39) {
  $wsSet = $wb.Worksheets.Item("Setup")
  $wsC = $wb.Worksheets.Item("Costs")
  $wsR = $wb.Worksheets.Item("Revenue")
  $wsLn = $wb.Worksheets.Item("Loans")
  foreach ($u in @($wsSet,$wsC,$wsR,$wsLn)) { try { if ($u.ProtectContents) { $u.Unprotect() } } catch {} }

  $wsSet.Range("C5").Value2 = [string]$deal.setup.project_name
  $wsSet.Range("C7").Value2 = [string]$deal.setup.state
  $wsSet.Range("C14").Value2 = 120.0
  $wsSet.Range("C15").Value2 = 64.35
  $wsSet.Range("C17").Value2 = 240
  $wsSet.Range("C18").Value2 = "FEASIBILITY"
  $wsSet.Range("H20").Value2 = [int]$deal.setup.num_stages
  for ($i = 0; $i -lt $deal.setup.stages.Count; $i++) {
    $st = $deal.setup.stages[$i]; $rn = 22 + $i
    $wsSet.Range("H$rn").Value2 = [string]$st.name
    $wsSet.Range("L$rn").Value2 = [double]$st.lots
  }

  $wsC.Range("C4").Value2 = [double]$deal.costs.land_price_inc_gst
  $wsC.Range("E11").Value2 = "Deposit"
  $wsC.Range("F11").Value2 = 0.1
  $wsC.Range("H11").Value2 = 2
  $wsC.Range("H31").Value2 = 12
  $wsC.Range("C257").Value2 = 1
  $wsC.Range("C564").Value2 = 1
  $wsC.Range("C871").Value2 = 1
  $wsC.Range("D260").Value2 = "Civil Engineer"
  $wsC.Range("E260").Value2 = "Lot"
  $wsC.Range("G260").Value2 = 3500
  $wsC.Range("I260").Value2 = 6
  $wsC.Range("J260").Value2 = 12
  $wsC.Range("K260").Value2 = "S"
  $wsC.Range("L260").Value2 = "R"
  $wsC.Range("D567").Value2 = "Civil Works"
  $wsC.Range("E567").Value2 = "Lot"
  $wsC.Range("G567").Value2 = 95000
  $wsC.Range("I567").Value2 = 12
  $wsC.Range("J567").Value2 = 24
  $wsC.Range("K567").Value2 = "S"
  $wsC.Range("L567").Value2 = "R"

  $psCol = if ($isV39) { "K" } else { "J" }
  $stCol = if ($isV39) { "M" } else { "L" }
  $spCol = if ($isV39) { "N" } else { "M" }
  $esCol = if ($isV39) { "R" } else { "Q" }
  $frCol = if ($isV39) { "Q" } else { "P" }
  for ($i = 0; $i -lt $deal.setup.stages.Count; $i++) {
    $rn = 7 + $i
    $wsR.Range("F$rn").Value2 = 450
    $wsR.Range("G$rn").Value2 = 420000 + ($i * 5000)
    $wsR.Range("$psCol$rn").Value2 = 12 + ($i * 6)
    $wsR.Range("$stCol$rn").Value2 = 24 + ($i * 6)
    $wsR.Range("$spCol$rn").Value2 = 6
    $wsR.Range("$frCol$rn").Value2 = "M"
    $wsR.Range("$esCol$rn").Value2 = "S"
  }
}

function Read-Kpis($wb) {
  $wsSum = $wb.Worksheets.Item("Summary")
  $wsF = $wb.Worksheets.Item("Funding")
  $wsCP = $wb.Worksheets.Item("Critical Path")
  return @{
    Lots      = [double]($wsSum.Range("E19").Value2)
    GrossRev  = [double]($wsF.Range("E9").Value2)
    NetRev    = [double]($wsF.Range("E11").Value2)
    TotCosts  = [double]($wsF.Range("E17").Value2)
    NetProfit = [double]($wsF.Range("E18").Value2)
    Margin    = [double]($wsF.Range("E19").Value2)
    PeakDebt  = [double]($wsF.Range("E22").Value2)
    PeakEq    = [double]($wsF.Range("E23").Value2)
    LastStlM  = [double]($wsCP.Range("G18").Value2)
  }
}

$deal = Get-Content $DealJsonPath -Raw | ConvertFrom-Json
$tmpA = Join-Path $env:TEMP ("xfeaso_rt_a_" + [guid]::NewGuid().ToString("N") + ".xlsx")
$tmpB = Join-Path $env:TEMP ("xfeaso_rt_b_" + [guid]::NewGuid().ToString("N") + ".xlsx")
Copy-Safe $BaselineXlsx $tmpA
Copy-Safe $CandidateXlsx $tmpB

$excelA = $null
$excelB = $null
$wbA = $null; $wbB = $null
$fails = New-Object System.Collections.Generic.List[string]
$passes = New-Object System.Collections.Generic.List[string]

try {
  # Baseline (v38) in isolated Excel instance
  $excelA = New-Object -ComObject Excel.Application
  $excelA.Visible = $false
  $excelA.DisplayAlerts = $false
  $excelA.ScreenUpdating = $false
  $excelA.AskToUpdateLinks = $false
  $excelA.EnableEvents = $false
  Write-Output "Opening baseline: $BaselineXlsx (copy: $tmpA)"
  $wbA = $excelA.Workbooks.Open($tmpA, 0, $false)
  if ($null -eq $wbA) { throw "Workbooks.Open returned null for baseline $BaselineXlsx" }
  Start-Sleep -Milliseconds 500
  Set-CalcMode $excelA -4135
  Populate-Deal $wbA $deal $false
  Set-CalcMode $excelA -4105
  $excelA.CalculateFullRebuild(); Wait-Calc $excelA
  $kA = Read-Kpis $wbA
  $wbA.Close($false); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbA) | Out-Null; $wbA = $null
  $excelA.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelA) | Out-Null; $excelA = $null
  Start-Sleep -Seconds 2

  # Candidate (v39) in fresh isolated Excel instance
  $excelB = New-Object -ComObject Excel.Application
  $excelB.Visible = $false
  $excelB.DisplayAlerts = $false
  $excelB.ScreenUpdating = $false
  $excelB.AskToUpdateLinks = $false
  $excelB.EnableEvents = $false
  $excel = $excelB
  Write-Output "Opening candidate: $CandidateXlsx (copy: $tmpB)"
  $wbB = $excelB.Workbooks.Open($tmpB, 0, $false)
  if ($null -eq $wbB) { throw "Workbooks.Open returned null for candidate $CandidateXlsx" }
  Start-Sleep -Milliseconds 500
  Set-CalcMode $excelB -4135
  Populate-Deal $wbB $deal $true
  Set-CalcMode $excelB -4105
  $excelB.CalculateFullRebuild(); Wait-Calc $excelB
  $kB = Read-Kpis $wbB

  Write-Output "=== GOLDEN-DEAL PARITY (v38 vs v39) ==="
  foreach ($k in @("Lots","GrossRev","NetRev","TotCosts","NetProfit","Margin","PeakDebt","PeakEq","LastStlM")) {
    $tol = if ($k -eq "Margin") { 0.0001 } else { 1.0 }
    $diff = [math]::Abs($kB[$k] - $kA[$k])
    if ($diff -le $tol) {
      $msg = "[PASS] $k : v38=$($kA[$k]) | v39=$($kB[$k]) | diff=$diff"
      $passes.Add($msg); Write-Output $msg
    } else {
      $msg = "[FAIL] $k : v38=$($kA[$k]) | v39=$($kB[$k]) | diff=$diff (> $tol)"
      $fails.Add($msg); Write-Output $msg
    }
  }

  # Feature Test 1: Buyer Rebates ($10,000/lot on Stage 1)
  $wsR = $wbB.Worksheets.Item("Revenue")
  $wsR.Range("H7").Value2 = 10000
  $excel.CalculateFullRebuild(); Wait-Calc $excel
  $grAfterRebate = [double]($wbB.Worksheets.Item("Funding").Range("E9").Value2)
  $rebDrop = $kB["GrossRev"] - $grAfterRebate
  if ($rebDrop -gt 100000) {
    $msg = "[PASS] Buyer Rebate (`$10k/lot Stage 1) reduced Gross Rev by $rebDrop"
    $passes.Add($msg); Write-Output $msg
  } else {
    $msg = "[FAIL] Buyer Rebate had insufficient impact: drop=$rebDrop"
    $fails.Add($msg); Write-Output $msg
  }
  $wsR.Range("H7").ClearContents() | Out-Null

  # Feature Test 2: ICP Credit (-$500,000 Statutory)
  $wsC = $wbB.Worksheets.Item("Costs")
  $wsC.Range("D874").Value2 = "ICP Credit Test"
  $wsC.Range("E874").Value2 = "Fixed"
  $wsC.Range("G874").Value2 = -500000
  $wsC.Range("I874").Value2 = 12
  $wsC.Range("J874").Value2 = 1
  $wsC.Range("M874").Value2 = "N"
  $excel.CalculateFullRebuild(); Wait-Calc $excel
  $tcAfterIcp = [double]($wbB.Worksheets.Item("Funding").Range("E17").Value2)
  $icpDrop = $kB["TotCosts"] - $tcAfterIcp
  if ($icpDrop -gt 400000) {
    $msg = "[PASS] ICP Credit (-`$500k Statutory) reduced Total Costs by $icpDrop"
    $passes.Add($msg); Write-Output $msg
  } else {
    $msg = "[FAIL] ICP Credit had insufficient impact: drop=$icpDrop"
    $fails.Add($msg); Write-Output $msg
  }

  # Feature Test 3: JV Waterfall Reconciliation (Both Modes)
  $wsJV = $wbB.Worksheets.Item("JV Waterfall")
  foreach ($mode in @("Equity Waterfall", "Landowner PDA")) {
    $mStr = [string]$mode
    $wsJV.Cells.Item(5, 4).Value2 = $mStr
    $excel.CalculateFullRebuild(); Wait-Calc $excel
    $chk = [string]($wsJV.Cells.Item(34, 5).Value2)
    $diff = [double]($wsJV.Cells.Item(34, 6).Value2)
    if ($chk -eq "RECONCILED" -and [math]::Abs($diff) -lt 1.0) {
      $msg = "[PASS] JV Waterfall ($mStr): $chk (diff=$diff) | PartyA IRR=$($wsJV.Cells.Item(33, 6).Value2) | PartyB IRR=$($wsJV.Cells.Item(33, 7).Value2)"
      $passes.Add($msg); Write-Output $msg
    } else {
      $msg = "[FAIL] JV Waterfall ($mStr): $chk (diff=$diff)"
      $fails.Add($msg); Write-Output $msg
    }
  }

  $wbB.Close($false); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbB) | Out-Null; $wbB = $null
} finally {
  if ($null -ne $wbA) { try { $wbA.Close($false) } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbA) | Out-Null } catch {} }
  if ($null -ne $wbB) { try { $wbB.Close($false) } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbB) | Out-Null } catch {} }
  if ($null -ne $excelA) { try { $excelA.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelA) | Out-Null } catch {} }
  if ($null -ne $excelB) { try { $excelB.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelB) | Out-Null } catch {} }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Remove-Item $tmpA -Force -ErrorAction SilentlyContinue
  Remove-Item $tmpB -Force -ErrorAction SilentlyContinue
}

Write-Output ""
Write-Output "SUMMARY: PASSED=$($passes.Count) | FAILED=$($fails.Count)"
if ($fails.Count -gt 0) { exit 1 } else { exit 0 }
