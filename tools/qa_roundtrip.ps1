param(
  [string]$BaselineXlsx = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v38.xlsx",
  [string]$CandidateXlsx = "c:\Projects\land-feaso-sidebar\template\AU_Land_Feaso_Template_v39.xlsx",
  [string]$DealJsonPath = "c:\Projects\land-feaso-sidebar\samples\Project_in_Kagaru_Deal.json"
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

function Retry-Com([scriptblock]$sb, [int]$tries = 30, [int]$delayMs = 300) {
  for ($t = 0; $t -lt $tries; $t++) {
    try { return (& $sb) } catch {
      if ($t -eq ($tries - 1)) { throw }
      Start-Sleep -Milliseconds $delayMs
    }
  }
}

function Wait-Calc($excel, [int]$sec = 120) {
  $sw = [System.Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt $sec) {
    try {
      if ($excel.CalculationState -eq 0) {
        Start-Sleep -Milliseconds 350
        return
      }
    } catch {}
    Start-Sleep -Milliseconds 150
  }
  throw "Excel calc timed out"
}

function Copy-Safe([string]$src, [string]$dst) {
  $inFs = New-Object System.IO.FileStream($src, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
  $outFs = New-Object System.IO.FileStream($dst, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
  $inFs.CopyTo($outFs); $outFs.Close(); $inFs.Close()
}

function Col-ToIdx([string]$col) {
  $n = 0
  foreach ($ch in $col.ToUpperInvariant().ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }
  return $n
}

function Idx-ToCol([int]$idx) {
  $s = ""; $n = $idx
  while ($n -gt 0) {
    $rem = [int](($n - 1) % 26)
    $s = [char]([int](65 + $rem)) + $s
    $n = [int][math]::Floor(($n - 1) / 26)
  }
  return $s
}

function Shift-RevColIdx([int]$ci, [double]$srcVer, [bool]$dstV31, [bool]$dstV39) {
  $c = $ci
  $srcV31 = ($srcVer -ge 1.4)
  $srcV39 = ($srcVer -ge 1.9)
  if (-not $srcV31 -and $dstV31 -and $c -ge 16) { $c++ }
  if (-not $srcV39 -and $dstV39 -and $c -ge 8)  { $c++ }
  if ($srcV39 -and -not $dstV39 -and $c -ge 9)  { $c-- }
  if ($srcV31 -and -not $dstV31 -and $c -ge 17) { $c-- }
  return $c
}

function Shift-RevFormula($val, [bool]$isOnRevSheet, [double]$srcVer, [bool]$dstV31, [bool]$dstV39) {
  if ($val -isnot [string] -or -not $val.StartsWith("=")) { return $val }
  if ((($srcVer -ge 1.9) -eq $dstV39) -and (($srcVer -ge 1.4) -eq $dstV31)) { return $val }
  $parts = [regex]::Split($val, '("[^"]*")')
  $rx = [regex]'(?:''[^'']+''|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|(?<![A-Za-z0-9_!''$])(\$?)([A-Z]{1,3})(\$?\d+)(?![A-Za-z0-9_!(])'
  for ($i = 0; $i -lt $parts.Length; $i += 2) {
    $parts[$i] = $rx.Replace($parts[$i], {
      param($m)
      $full = $m.Value
      if ($full.Contains("!")) {
        if ($full -match "^'?Revenue'?!") {
          return [regex]::Replace($full, '(\$?)([A-Z]{1,3})(\$?\d+)', {
            param($m2)
            $ni = Shift-RevColIdx (Col-ToIdx $m2.Groups[2].Value) $srcVer $dstV31 $dstV39
            return $m2.Groups[1].Value + (Idx-ToCol $ni) + $m2.Groups[3].Value
          })
        }
        return $full
      }
      if (-not $isOnRevSheet) { return $full }
      $ni = Shift-RevColIdx (Col-ToIdx $m.Groups[2].Value) $srcVer $dstV31 $dstV39
      return $m.Groups[1].Value + (Idx-ToCol $ni) + $m.Groups[3].Value
    })
  }
  return ($parts -join "")
}

function Expand-RowFormula($val, [int]$rn) {
  if ($null -eq $val) { return "" }
  if ($val -is [string] -and $val.StartsWith("=") -and $rn -gt 0) {
    return $val.Replace("{R}", [string]$rn)
  }
  return $val
}

function Set-Cell($ws, [string]$addr, $val, [int]$rn, [bool]$isRev, [double]$srcVer, [bool]$dstV31, [bool]$dstV39) {
  if ($null -eq $val) { return }
  if ($val -is [string]) {
    $sv = Expand-RowFormula $val $rn
    $sv = Shift-RevFormula $sv $isRev $srcVer $dstV31 $dstV39
    if ($sv.StartsWith("=")) {
      Retry-Com { $r = $ws.Range($addr); $r.Formula = [string]$sv } | Out-Null
    } else {
      Retry-Com { $r = $ws.Range($addr); $r.Value2 = [string]$sv } | Out-Null
    }
  } else {
    $dv = [double]$val
    Retry-Com { $r = $ws.Range($addr); $r.Value2 = [double]$dv } | Out-Null
  }
}

function Iso-ToSerial([string]$iso) {
  if ([string]::IsNullOrWhiteSpace($iso)) { return $null }
  if ($iso -match '^(\d{4})-(\d{2})-(\d{2})') {
    $dt = New-Object DateTime([int]$Matches[1], [int]$Matches[2], [int]$Matches[3])
    return ($dt - (New-Object DateTime(1899, 12, 30))).TotalDays
  }
  return $null
}

function Has-Prop($obj, [string]$name) {
  if ($null -eq $obj) { return $false }
  return ($null -ne $obj.PSObject.Properties[$name])
}

function Detect-IsV39($wb) {
  $wsC = Retry-Com { $wb.Worksheets.Item("Costs") }
  $tplTag = Retry-Com { [string]$wsC.Range("V1").Value2 }
  if ($tplTag -match '^v(\d+)$') { return ([int]$Matches[1] -ge 39) }
  return $false
}

function Populate-Deal($wb, $deal, [bool]$isV39) {
  $srcVer = 1.0
  if ((Has-Prop $deal "meta") -and (Has-Prop $deal.meta "schema_version")) {
    [void][double]::TryParse([string]$deal.meta.schema_version, [ref]$srcVer)
  }
  $dstV31 = $true

  $wsSet = Retry-Com { $wb.Worksheets.Item("Setup") }
  $wsC   = Retry-Com { $wb.Worksheets.Item("Costs") }
  $wsR   = Retry-Com { $wb.Worksheets.Item("Revenue") }
  $wsCP  = Retry-Com { $wb.Worksheets.Item("Critical Path") }
  foreach ($u in @($wsSet,$wsC,$wsR,$wsCP)) {
    try { if ($u.ProtectContents) { $u.Unprotect() } } catch {}
  }

  # 1. Setup
  $st = $deal.setup
  Set-Cell $wsSet "C5" $st.project_name 0 $false $srcVer $dstV31 $isV39
  if (Has-Prop $st "state") { Set-Cell $wsSet "C7" $st.state 0 $false $srcVer $dstV31 $isV39 }
  if (Has-Prop $st "start_date") {
    $ser = Iso-ToSerial ([string]$st.start_date)
    if ($null -ne $ser) { Set-Cell $wsSet "C13" $ser 0 $false $srcVer $dstV31 $isV39 }
  }
  if (Has-Prop $st "site_area_ha") { Set-Cell $wsSet "C14" $st.site_area_ha 0 $false $srcVer $dstV31 $isV39 }
  if (Has-Prop $st "nda_ha")       { Set-Cell $wsSet "C15" $st.nda_ha 0 $false $srcVer $dstV31 $isV39 }
  if (Has-Prop $st "horizon_months") { Set-Cell $wsSet "C17" ([int]$st.horizon_months) 0 $false $srcVer $dstV31 $isV39 }
  if (Has-Prop $st "project_mode")   { Set-Cell $wsSet "C18" ([string]$st.project_mode) 0 $false $srcVer $dstV31 $isV39 }
  if (Has-Prop $st "gst_treatment")  { Set-Cell $wsSet "C22" ([string]$st.gst_treatment) 0 $false $srcVer $dstV31 $isV39 }
  $nStg = [int]$st.num_stages
  Set-Cell $wsSet "H20" $nStg 0 $false $srcVer $dstV31 $isV39
  foreach ($sg in $st.stages) {
    $idx = [int]$sg.idx
    if ($idx -ge 1 -and $idx -le 50) {
      $rn = 21 + $idx
      Set-Cell $wsSet "H$rn" ([string]$sg.name) 0 $false $srcVer $dstV31 $isV39
      if (Has-Prop $sg "lots") { Set-Cell $wsSet "L$rn" ([double]$sg.lots) 0 $false $srcVer $dstV31 $isV39 }
    }
  }

  # 2. Critical Path (real JSON assumptions + legacy overrides / stage_matrix)
  if (Has-Prop $deal "critical_path") {
    $cp = $deal.critical_path
    if (Has-Prop $cp "assumptions") {
      $cpa = $cp.assumptions
      $cpMap = @(
        @("G5","presale_m"), @("G6","sales_rate"), @("G7","presale_pct"),
        @("G8","const_m"), @("G9","da_m"), @("G10","cs_m"),
        @("G12","prof_pct"), @("G13","stat_m_prior"), @("G14","buf_m")
      )
      foreach ($pair in $cpMap) {
        if (Has-Prop $cpa $pair[1]) {
          $val = $cpa.PSObject.Properties[$pair[1]].Value
          if ($null -ne $val) { Set-Cell $wsCP $pair[0] $val 0 $false $srcVer $dstV31 $isV39 }
        }
      }
      if ((Has-Prop $cpa "qps_link") -and ([string]$cpa.qps_link).ToUpper() -eq "Y") {
        Set-Cell $wsCP "G15" "Y" 0 $false $srcVer $dstV31 $isV39
      } else {
        Set-Cell $wsCP "G15" "N" 0 $false $srcVer $dstV31 $isV39
      }
    }
    $hasOvr = (Has-Prop $cp "overrides") -and (@($cp.overrides).Count -gt 0)
    $hasMat = (Has-Prop $cp "stage_matrix") -and (@($cp.stage_matrix).Count -gt 0)
    if ($hasOvr -or $hasMat) {
      Set-Cell $wsCP "G17" "Detailed" 0 $false $srcVer $dstV31 $isV39
      if ($hasMat) {
        foreach ($en in $cp.stage_matrix) {
          $idx = [int]$en.idx; $col = Idx-ToCol (5 + $idx)
          if (Has-Prop $en "da_m")    { Set-Cell $wsCP "${col}29" $en.da_m 0 $false $srcVer $dstV31 $isV39 }
          if (Has-Prop $en "const_m") { Set-Cell $wsCP "${col}31" $en.const_m 0 $false $srcVer $dstV31 $isV39 }
        }
      } elseif ($hasOvr) {
        foreach ($o in $cp.overrides) {
          $idx = [int]$o.idx; $col = Idx-ToCol (5 + $idx)
          if ((Has-Prop $o "da_ovr") -and ($null -ne $o.da_ovr))       { Set-Cell $wsCP "${col}29" $o.da_ovr 0 $false $srcVer $dstV31 $isV39 }
          if ((Has-Prop $o "const_ovr") -and ($null -ne $o.const_ovr)) { Set-Cell $wsCP "${col}31" $o.const_ovr 0 $false $srcVer $dstV31 $isV39 }
        }
      }
    }
  }

  # 3. Revenue stages & superlots (REAL JSON formulas shifted via Shift-RevFormula!)
  $psCol = if ($isV39) { "K" } else { "J" }
  $stCol = if ($isV39) { "M" } else { "L" }
  $spCol = if ($isV39) { "N" } else { "M" }
  $m1Col = if ($isV39) { "P" } else { "O" }
  $frCol = if ($isV39) { "Q" } else { "P" }
  $esCol = if ($isV39) { "R" } else { "Q" }
  $rv = $deal.revenue
  foreach ($s in $rv.stages) {
    $idx = [int]$s.idx
    if ($idx -ge 1 -and $idx -le 50) {
      $rn = 6 + $idx
      if (Has-Prop $s "avg_size")      { Set-Cell $wsR "F$rn" $s.avg_size $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "avg_price")     { Set-Cell $wsR "G$rn" $s.avg_price $rn $true $srcVer $dstV31 $isV39 }
      if ($isV39 -and (Has-Prop $s "rebate")) { Set-Cell $wsR "H$rn" $s.rebate $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "presale_m")     { Set-Cell $wsR "$psCol$rn" $s.presale_m $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "settle_m")      { Set-Cell $wsR "$stCol$rn" $s.settle_m $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "settle_span")   { Set-Cell $wsR "$spCol$rn" $s.settle_span $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "m1_settle_pct") { Set-Cell $wsR "$m1Col$rn" $s.m1_settle_pct $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "settle_freq")   { Set-Cell $wsR "$frCol$rn" ([string]$s.settle_freq) $rn $true $srcVer $dstV31 $isV39 }
      if (Has-Prop $s "esc")           { Set-Cell $wsR "$esCol$rn" ([string]$s.esc) $rn $true $srcVer $dstV31 $isV39 }
    }
  }
  if ((Has-Prop $rv "num_superlots") -and [int]$rv.num_superlots -gt 0) {
    Set-Cell $wsR "F60" ([int]$rv.num_superlots) 0 $true $srcVer $dstV31 $isV39
    foreach ($sl in $rv.superlots) {
      $idx = [int]$sl.idx
      if ($idx -ge 1 -and $idx -le 50) {
        $rn = 61 + $idx
        if (Has-Prop $sl "name")         { Set-Cell $wsR "C$rn" ([string]$sl.name) $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "area_ha")      { Set-Cell $wsR "E$rn" $sl.area_ha $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "price_ex_gst") { Set-Cell $wsR "G$rn" $sl.price_ex_gst $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "presale_m")    { Set-Cell $wsR "$psCol$rn" $sl.presale_m $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "settle_m")     { Set-Cell $wsR "$stCol$rn" $sl.settle_m $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "settle_span")  { Set-Cell $wsR "$spCol$rn" $sl.settle_span $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "m1_settle_pct"){ Set-Cell $wsR "$m1Col$rn" $sl.m1_settle_pct $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "settle_freq")  { Set-Cell $wsR "$frCol$rn" ([string]$sl.settle_freq) $rn $true $srcVer $dstV31 $isV39 }
        if (Has-Prop $sl "esc")          { Set-Cell $wsR "$esCol$rn" ([string]$sl.esc) $rn $true $srcVer $dstV31 $isV39 }
      }
    }
  }

  # 4. Costs (land price + active global lines so ICP credit & parity both exercise costs)
  if ((Has-Prop $deal.costs "land_price_inc_gst") -and $null -ne $deal.costs.land_price_inc_gst) {
    Set-Cell $wsC "C4" ([double]$deal.costs.land_price_inc_gst) 0 $false $srcVer $dstV31 $isV39
  }
  Set-Cell $wsC "E11" "Deposit" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "F11" 0.1 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "H11" 2 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "H31" 12 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "C257" 1 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "C564" 1 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "C871" 1 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "D260" "Civil Engineer" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "E260" "Lot" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "G260" 3500 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "I260" 6 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "J260" 12 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "K260" "S" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "L260" "R" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "D567" "Civil Works" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "E567" "Lot" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "G567" 95000 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "I567" 12 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "J567" 24 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "K567" "S" 0 $false $srcVer $dstV31 $isV39
  Set-Cell $wsC "L567" "R" 0 $false $srcVer $dstV31 $isV39
}

function Scan-KeySheetErrors($wb, [string[]]$names) {
  $errs = New-Object System.Collections.Generic.List[string]
  foreach ($nm in $names) {
    $ws = $null
    try { $ws = $wb.Worksheets.Item($nm) } catch { continue }
    $ur = $ws.UsedRange
    $r0 = [int]$ur.Row
    $c0 = [int]$ur.Column
    $vals = $ur.Value2
    if ($null -eq $vals -or $vals -isnot [System.Array]) { continue }
    $rLo = $vals.GetLowerBound(0); $rHi = $vals.GetUpperBound(0)
    $cLo = $vals.GetLowerBound(1); $cHi = $vals.GetUpperBound(1)
    for ($r = $rLo; $r -le $rHi; $r++) {
      for ($c = $cLo; $c -le $cHi; $c++) {
        $v = $vals.GetValue($r, $c)
        if ($v -is [int] -and $ERR_CODES.ContainsKey($v)) {
          $errs.Add("$nm!$(Idx-ToCol ($c0 + $c - $cLo))$($r0 + $r - $rLo)=$($ERR_CODES[$v])")
          if ($errs.Count -ge 20) { return $errs }
        }
      }
    }
  }
  return $errs
}

function Read-Snapshot($wb, [int]$nStg, [bool]$isV39) {
  $wsSum = Retry-Com { $wb.Worksheets.Item("Summary") }
  $wsF   = Retry-Com { $wb.Worksheets.Item("Funding") }
  $wsCP  = Retry-Com { $wb.Worksheets.Item("Critical Path") }
  $wsR   = Retry-Com { $wb.Worksheets.Item("Revenue") }
  $wsC   = Retry-Com { $wb.Worksheets.Item("Costs") }
  $tplTag = Retry-Com { [string]$wsC.Range("V1").Value2 }
  $wbIsV39 = $false
  if ($tplTag -match '^v(\d+)$') { $wbIsV39 = ([int]$Matches[1] -ge 39) }
  $stCol = if ($wbIsV39) { "M" } else { "L" }
  $erCol = if ($wbIsV39) { "S" } else { "R" }
  $settleStarts = @()
  $escRevs = @()
  for ($i = 1; $i -le $nStg; $i++) {
    $rn = 6 + $i
    $settleStarts += Retry-Com { [double]$wsR.Range("$stCol$rn").Value2 }
    $escRevs      += Retry-Com { [double]$wsR.Range("$erCol$rn").Value2 }
  }
  return @{
    Lots         = Retry-Com { [double]$wsSum.Range("E19").Value2 }
    GrossRev     = Retry-Com { [double]$wsF.Range("E9").Value2 }
    NetRev       = Retry-Com { [double]$wsF.Range("E11").Value2 }
    TotCosts     = Retry-Com { [double]$wsF.Range("E17").Value2 }
    NetProfit    = Retry-Com { [double]$wsF.Range("E18").Value2 }
    Margin       = Retry-Com { [double]$wsF.Range("E19").Value2 }
    PeakDebt     = Retry-Com { [double]$wsF.Range("E22").Value2 }
    PeakEq       = Retry-Com { [double]$wsF.Range("E23").Value2 }
    LastStlM     = Retry-Com { [double]$wsCP.Range("G18").Value2 }
    SettleStarts = $settleStarts
    EscRevs      = $escRevs
  }
}

$deal = Get-Content $DealJsonPath -Raw | ConvertFrom-Json
$nStg = [int]$deal.setup.num_stages
$tmpA = Join-Path $env:TEMP ("xfeaso_rt_a_" + [guid]::NewGuid().ToString("N") + ".xlsx")
$tmpB = Join-Path $env:TEMP ("xfeaso_rt_b_" + [guid]::NewGuid().ToString("N") + ".xlsx")
Copy-Safe $BaselineXlsx $tmpA
Copy-Safe $CandidateXlsx $tmpB

$excelA = $null; $excelB = $null
$wbA = $null; $wbB = $null
$fails = New-Object System.Collections.Generic.List[string]
$passes = New-Object System.Collections.Generic.List[string]

try {
  # Baseline (v38) in isolated Excel instance
  $excelA = New-Object -ComObject Excel.Application
  $excelA.Visible = $false; $excelA.DisplayAlerts = $false; $excelA.ScreenUpdating = $false; $excelA.AskToUpdateLinks = $false; $excelA.EnableEvents = $false
  Write-Output "Deal: $DealJsonPath ($nStg stages)"
  Write-Output "Opening baseline: $BaselineXlsx"
  $wbA = $excelA.Workbooks.Open($tmpA, 0, $false)
  if ($null -eq $wbA) { throw "Workbooks.Open returned null for baseline" }
  Start-Sleep -Milliseconds 500
  Retry-Com { $excelA.Calculation = -4135 } | Out-Null
  $baseV39 = Detect-IsV39 $wbA
  Populate-Deal $wbA $deal $baseV39
  Retry-Com { $excelA.Calculation = -4105 } | Out-Null
  Retry-Com { $excelA.CalculateFullRebuild() } | Out-Null
  Wait-Calc $excelA
  $kA = Read-Snapshot $wbA $nStg $baseV39
  $wbA.Close($false); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbA) | Out-Null; $wbA = $null
  $excelA.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelA) | Out-Null; $excelA = $null
  Start-Sleep -Seconds 2

  # Candidate (v39) in fresh isolated Excel instance
  $excelB = New-Object -ComObject Excel.Application
  $excelB.Visible = $false; $excelB.DisplayAlerts = $false; $excelB.ScreenUpdating = $false; $excelB.AskToUpdateLinks = $false; $excelB.EnableEvents = $false
  Write-Output "Opening candidate: $CandidateXlsx"
  $wbB = $excelB.Workbooks.Open($tmpB, 0, $false)
  if ($null -eq $wbB) { throw "Workbooks.Open returned null for candidate" }
  Start-Sleep -Milliseconds 500
  Retry-Com { $excelB.Calculation = -4135 } | Out-Null
  $candV39 = Detect-IsV39 $wbB
  Populate-Deal $wbB $deal $candV39
  Retry-Com { $excelB.Calculation = -4105 } | Out-Null
  Retry-Com { $excelB.CalculateFullRebuild() } | Out-Null
  Wait-Calc $excelB
  $kB = Read-Snapshot $wbB $nStg $candV39

  Write-Output "=== KEY-SHEET ERROR SCAN (v39) ==="
  $kErrs = @(Scan-KeySheetErrors $wbB @("Revenue","Summary","Funding","Critical Path","JV Waterfall"))
  if ($kErrs.Count -eq 0) {
    $msg = "[PASS] 0 formula errors across Revenue, Summary, Funding, Critical Path, JV Waterfall"
    $passes.Add($msg); Write-Output $msg
  } else {
    $msg = "[FAIL] Formula errors found ($($kErrs.Count)): $($kErrs -join '; ')"
    $fails.Add($msg); Write-Output $msg
  }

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

  Write-Output "=== PER-STAGE SETTLE START & REV ESCALATED PARITY ==="
  $ssList = @()
  $stageFail = $false
  for ($i = 0; $i -lt $nStg; $i++) {
    $sd = [math]::Abs($kB.SettleStarts[$i] - $kA.SettleStarts[$i])
    $ed = [math]::Abs($kB.EscRevs[$i] - $kA.EscRevs[$i])
    $ssList += "S$($i+1)=$($kB.SettleStarts[$i])"
    if ($sd -gt 0.001 -or $ed -gt 1.0) {
      $stageFail = $true
      $msg = "[FAIL] Stage $($i+1): SettleStart v38=$($kA.SettleStarts[$i]) vs v39=$($kB.SettleStarts[$i]) | EscRev diff=$ed"
      $fails.Add($msg); Write-Output $msg
    }
  }
  if (-not $stageFail) {
    $msg = "[PASS] All $nStg stages SettleStart & EscRev match (diff=0): $($ssList -join ', ')"
    $passes.Add($msg); Write-Output $msg
  }

  # Feature Test 1: Buyer Rebates ($10k/lot Stage 1)
  $wsR = Retry-Com { $wbB.Worksheets.Item("Revenue") }
  Retry-Com { $wsR.Range("H7").Value2 = 10000 } | Out-Null
  Retry-Com { $excelB.CalculateFullRebuild() } | Out-Null; Wait-Calc $excelB
  $grAfterRebate = Retry-Com { [double]($wbB.Worksheets.Item("Funding").Range("E9").Value2) }
  $rebDrop = $kB["GrossRev"] - $grAfterRebate
  if ($rebDrop -gt 100000) {
    $msg = "[PASS] Buyer Rebate (`$10k/lot Stage 1) reduced Gross Rev by $rebDrop"
    $passes.Add($msg); Write-Output $msg
  } else {
    $msg = "[FAIL] Buyer Rebate had insufficient impact: drop=$rebDrop"
    $fails.Add($msg); Write-Output $msg
  }
  Retry-Com { $wsR.Range("H7").ClearContents() } | Out-Null

  # Feature Test 2: ICP Credit (-$500k Statutory)
  $wsC = Retry-Com { $wbB.Worksheets.Item("Costs") }
  Retry-Com { $wsC.Range("D874").Value2 = "ICP Credit Test" } | Out-Null
  Retry-Com { $wsC.Range("E874").Value2 = "Fixed" } | Out-Null
  Retry-Com { $wsC.Range("G874").Value2 = -500000 } | Out-Null
  Retry-Com { $wsC.Range("I874").Value2 = 12 } | Out-Null
  Retry-Com { $wsC.Range("J874").Value2 = 1 } | Out-Null
  Retry-Com { $wsC.Range("M874").Value2 = "N" } | Out-Null
  Retry-Com { $excelB.CalculateFullRebuild() } | Out-Null; Wait-Calc $excelB
  $tcAfterIcp = Retry-Com { [double]($wbB.Worksheets.Item("Funding").Range("E17").Value2) }
  $icpDrop = $kB["TotCosts"] - $tcAfterIcp
  if ($icpDrop -gt 400000) {
    $msg = "[PASS] ICP Credit (-`$500k Statutory) reduced Total Costs by $icpDrop"
    $passes.Add($msg); Write-Output $msg
  } else {
    $msg = "[FAIL] ICP Credit had insufficient impact: drop=$icpDrop"
    $fails.Add($msg); Write-Output $msg
  }

  # Feature Test 3: JV Waterfall Reconciliation (Both Modes)
  $wsJV = Retry-Com { $wbB.Worksheets.Item("JV Waterfall") }
  foreach ($mode in @("Equity Waterfall", "Landowner PDA")) {
    $mStr = [string]$mode
    Retry-Com { $wsJV.Range("D5").Value = $mStr } | Out-Null
    Retry-Com { $excelB.CalculateFullRebuild() } | Out-Null; Wait-Calc $excelB
    $chk  = Retry-Com { [string]$wsJV.Range("E34").Value2 }
    $diff = Retry-Com { [double]$wsJV.Range("F34").Value2 }
    $irA  = Retry-Com { [string]$wsJV.Range("F33").Value2 }
    $irB  = Retry-Com { [string]$wsJV.Range("G33").Value2 }
    if ($chk -eq "RECONCILED" -and [math]::Abs($diff) -lt 1.0) {
      $msg = "[PASS] JV Waterfall ($mStr): $chk (diff=$diff) | PartyA IRR=$irA | PartyB IRR=$irB"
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
