# Cleanly remove xFEASO / NH Feaso Sidebar sideload registration
$AddinId = "8f4e2a10-7c3b-4d9e-9a12-202612040001"
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"

if (Test-Path $RegPath) {
    Remove-ItemProperty -Path $RegPath -Name $AddinId -ErrorAction SilentlyContinue
}
foreach ($dir in @(
    (Join-Path $env:LOCALAPPDATA "NHFeasoSidebar"),
    "C:\Users\Public\Documents\NHFeasoSidebar",
    (Join-Path $env:LOCALAPPDATA "LandFeasoSidebar"),
    "C:\Users\Public\Documents\LandFeasoSidebar"
)) {
    if (Test-Path $dir) { Remove-Item -Path $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
Write-Host "Removed xFEASO sideload entry. Restart Excel to apply." -ForegroundColor Green
