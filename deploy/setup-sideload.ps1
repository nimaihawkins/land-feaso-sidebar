# ==============================================================================
# xFEASO Sidebar (v0.29) - Zero-Admin Windows Desktop Excel Sideload Setup
# Writes ONLY to your per-user registry (HKCU) - no admin password required.
# ==============================================================================
$ErrorActionPreference = "Stop"

$AddinId = "8f4e2a10-7c3b-4d9e-9a12-202612040001"
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
$TemplateManifest = Join-Path $PSScriptRoot "manifest.xml"

if (-not (Test-Path $TemplateManifest)) {
    Write-Host "ERROR: manifest.xml not found next to this script." -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "=== xFEASO Sidebar (v0.29) - Zero-Admin Sideload Setup ===" -ForegroundColor Cyan
Write-Host "Enter your add-in URL (press Enter to use https://app.xfeaso.com)"
$SiteUrl = (Read-Host "Add-in URL [Press Enter for https://app.xfeaso.com]").Trim().TrimEnd("/")
if ([string]::IsNullOrWhiteSpace($SiteUrl)) {
    $SiteUrl = "https://app.xfeaso.com"
}

if ($SiteUrl -notmatch "^https://") {
    Write-Host "ERROR: URL must start with https:// (GitHub Pages always uses HTTPS)." -ForegroundColor Red
    exit 1
}

$TargetDir = Join-Path $env:LOCALAPPDATA "NHFeasoSidebar"
if ($TargetDir -match "\s") {
    $TargetDir = "C:\Users\Public\Documents\NHFeasoSidebar"
}
New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
$TargetManifest = Join-Path $TargetDir "manifest.xml"

$xml = Get-Content -Path $TemplateManifest -Raw -Encoding UTF8
$patched = $xml.Replace("https://YOUR-USERNAME.github.io/YOUR-REPO", $SiteUrl)
[System.IO.File]::WriteAllText($TargetManifest, $patched, (New-Object System.Text.UTF8Encoding($false)))

if (-not (Test-Path $RegPath)) {
    New-Item -Path $RegPath -Force | Out-Null
}
New-ItemProperty -Path $RegPath -Name $AddinId -Value $TargetManifest -PropertyType String -Force | Out-Null

Write-Host ""
Write-Host "SUCCESS! xFEASO manifest installed and registered:" -ForegroundColor Green
Write-Host "  Manifest : $TargetManifest"
Write-Host "  Hosted at: $SiteUrl/index.html?v=0.29"
Write-Host ""
Write-Host "Close all Excel windows, reopen AU_Land_Feaso_Template_v43.xlsx, and open:" -ForegroundColor Cyan
Write-Host "  Home -> Add-ins -> Developer Add-ins -> xFEASO"
Write-Host ""
