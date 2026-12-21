<#
  in.torma Jersey Studio v3.1 — Macro Setup Helper
  Mengecek folder GMS CorelDRAW yang terpasang dan menyalin file .bas ke Desktop agar mudah di-import (Alt+F11 -> Ctrl+M).
#>
$ErrorActionPreference = 'SilentlyContinue'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$BasSrc = Join-Path (Split-Path -Parent $ScriptDir) 'vba\inTorma_JerseyStudio_v3.bas'
$Desktop = [Environment]::GetFolderPath('Desktop')

Write-Host "=== in.torma Jersey Studio v3.1 Macro Helper ===" -ForegroundColor Cyan
if (-not (Test-Path $BasSrc)) {
  Write-Host "[ERR] Tidak menemukan $BasSrc" -ForegroundColor Red
  exit 1
}

$gmsPaths = Get-ChildItem -Path "$env:APPDATA\Corel" -Recurse -Directory -Filter "GMS" | Select-Object -ExpandProperty FullName
if ($gmsPaths) {
  Write-Host "Folder GMS CorelDRAW terdeteksi:" -ForegroundColor Green
  $gmsPaths | ForEach-Object { Write-Host "  - $_" }
} else {
  Write-Host "Folder GMS belum ditemukan (buka CorelDRAW minimal 1x)." -ForegroundColor Yellow
}

$target = Join-Path $Desktop 'inTorma_JerseyStudio_v3.bas'
Copy-Item $BasSrc $target -Force
Write-Host "`nDisalin ke: $target" -ForegroundColor Green
Write-Host "Langkah import di CorelDRAW:" -ForegroundColor Cyan
Write-Host "  1. Tekan Alt+F11 (VBA Editor)"
Write-Host "  2. Klik kanan GlobalMacros -> Import File (Ctrl+M)"
Write-Host "  3. Pilih inTorma_JerseyStudio_v3.bas di Desktop"
Write-Host "  4. Tekan Ctrl+S lalu jalankan Start_inTorma_Studio.bat"
