param(
  [string]$ImgDir = "c:\Projects\land-feaso-sidebar\website\images",
  [string]$OutDir = "c:\Projects\land-feaso-sidebar\store"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$edge = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
$ud = Join-Path $env:TEMP "edge_store_shots"

$slides = @(
  @{
    Out = "screenshot_01_summary.png"
    Kicker = "EXECUTIVE SUMMARY"
    Title = "Board-Ready. 100% Auditable. Zero Macros."
    Sub = "Banks, valuers, and JV partners open your .xlsx cleanly with no add-in required."
    Img = "preview_gantt.webp"
  },
  @{
    Out = "screenshot_02_critical_path.png"
    Kicker = "CRITICAL PATH ENGINE"
    Title = "One Sales Rate. Whole Programme."
    Sub = "Global, By Year, or By Stage sales rates with QPS equity nexus and Rolling Precincts."
    Img = "v42_critical_path.png"
  },
  @{
    Out = "screenshot_03_setup.png"
    Kicker = "PROJECT SETUP & ESCALATION"
    Title = "Built for Australian Subdivisions."
    Sub = "50 stages, 1-20 year horizon, LGA council rate defaults, and Simple/Complex escalation."
    Img = "v42_setup.png"
  },
  @{
    Out = "screenshot_04_costs.png"
    Kicker = "PROJECT COSTS & CASHFLOW"
    Title = "Live Cost Roll-Up & Flexible Spreads."
    Sub = "M/Q/A/S/DS spread codes, N/S/R escalation, GST basis toggle, and ICP credits."
    Img = "v42_costs.png"
  },
  @{
    Out = "screenshot_05_sensitivity.png"
    Kicker = "SENSITIVITY & STRESS TESTING"
    Title = "Instant 3-Colour Risk Heatmaps."
    Sub = 'Stress sales prices and dev costs with live Margin (%) and Net Profit ($M) matrices.'
    Img = "v42_sensitivity.png"
  }
)

$tmpHtml = Join-Path $env:TEMP "xfeaso_store_slide.html"
$logoUrl = ("file:///" + (Join-Path $ImgDir "xfeaso-header-dark.png").Replace('\','/'))

foreach ($s in $slides) {
  $imgUrl = ("file:///" + (Join-Path $ImgDir $s.Img).Replace('\','/'))
  $html = @"
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body { width: 1366px; height: 768px; overflow: hidden; background: #1B2420; font-family: "Segoe UI", Arial, sans-serif; }
  .canvas {
    width: 1366px; height: 768px; padding: 34px 48px 36px; display: flex; flex-direction: column; gap: 20px;
    background:
      linear-gradient(to right, rgba(255,255,255,0.03) 1px, transparent 1px) 0 0 / 36px 36px,
      linear-gradient(to bottom, rgba(255,255,255,0.03) 1px, transparent 1px) 0 0 / 36px 36px,
      radial-gradient(circle at 88% 12%, rgba(22,163,74,0.22), transparent 48%),
      #1B2420;
  }
  .hdr { display: flex; align-items: center; justify-content: space-between; }
  .hdr-left { display: flex; flex-direction: column; gap: 4px; }
  .kicker { font-family: Consolas, monospace; font-size: 13px; font-weight: 700; color: #4ADE80; letter-spacing: 0.12em; }
  h1 { font-family: Bahnschrift, "Arial Narrow", "Segoe UI", sans-serif; font-size: 40px; font-weight: 700; color: #fff; line-height: 1.05; letter-spacing: 0.01em; }
  .sub { font-size: 17px; color: #CBD5E1; margin-top: 2px; }
  .logo { height: 42px; }
  .frame {
    flex: 1; background: #fff; border: 2px solid #4ADE80; border-radius: 6px; overflow: hidden;
    box-shadow: 0 22px 50px rgba(0,0,0,0.45); display: flex; align-items: flex-start; justify-content: center;
    padding: 8px;
  }
  .frame img { max-width: 100%; max-height: 100%; object-fit: contain; display: block; }
  .ftr { display: flex; justify-content: space-between; font-family: Consolas, monospace; font-size: 12px; color: #94A3B8; }
</style>
</head>
<body>
  <div class="canvas">
    <div class="hdr">
      <div class="hdr-left">
        <div class="kicker">$($s.Kicker)</div>
        <h1>$($s.Title)</h1>
        <div class="sub">$($s.Sub)</div>
      </div>
      <img class="logo" src="$logoUrl" alt="xFEASO" />
    </div>
    <div class="frame"><img src="$imgUrl" alt="$($s.Title)" /></div>
    <div class="ftr"><span>xfeaso.com &middot; Template v42 &middot; Sidebar v0.28</span><span>100% Client-Side &middot; Microsoft Excel Add-in</span></div>
  </div>
</body>
</html>
"@
  [IO.File]::WriteAllText($tmpHtml, $html, (New-Object System.Text.UTF8Encoding($false)))
  $outPng = Join-Path $OutDir $s.Out
  $fileUrl = "file:///" + $tmpHtml.Replace('\','/')
  $p = Start-Process -FilePath $edge -ArgumentList @("--headless=new","--disable-gpu","--no-first-run","--user-data-dir=$ud","--window-size=1366,768","--hide-scrollbars","--screenshot=$outPng",$fileUrl) -PassThru -WindowStyle Hidden
  if (-not $p.WaitForExit(30000)) { $p.Kill(); throw "Edge timed out on $($s.Out)" }
  Write-Output ("Wrote " + $s.Out + " (" + (Get-Item $outPng).Length + " bytes)")
}
