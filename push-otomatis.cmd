@echo off
setlocal
set "SCRIPT_SELF=%~f0"
set "PROJECT_DIR=%~dp0"
if "%PROJECT_DIR:~-1%"=="\" set "PROJECT_DIR=%PROJECT_DIR:~0,-1%"
cd /d "%PROJECT_DIR%"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$lines = [System.IO.File]::ReadAllLines($env:SCRIPT_SELF, [System.Text.Encoding]::UTF8); $idx = [Array]::IndexOf($lines, '#__POWERSHELL__'); $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), ('sas_push_' + [System.Guid]::NewGuid().ToString('N') + '.ps1')); try { [System.IO.File]::WriteAllLines($tmp, $lines[($idx + 1)..($lines.Length - 1)], (New-Object System.Text.UTF8Encoding($false))); & $tmp; exit $LASTEXITCODE } finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } }"
exit /b %errorlevel%

#__POWERSHELL__
$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$projectDir = $env:PROJECT_DIR
if (-not $projectDir) { $projectDir = Split-Path -Parent $env:SCRIPT_SELF }
Set-Location -LiteralPath $projectDir

Write-Host "=================================================================" -ForegroundColor Cyan
Write-Host "   PUSH OTOMATIS SAS DUAL-HOST (APPS SCRIPT + GITHUB PAGES)" -ForegroundColor Cyan
Write-Host "=================================================================" -ForegroundColor Cyan
Write-Host "Folder Proyek : $projectDir" -ForegroundColor Gray

$backendDir = Join-Path $projectDir "backend"
$claspJsonPath = Join-Path $backendDir ".clasp.json"
$configJsPath = Join-Path $projectDir "assets\config.js"
$codeGsPath = Join-Path $backendDir "Code.gs"

if (-not (Test-Path -LiteralPath $claspJsonPath)) {
    Write-Host "[ERROR] backend\.clasp.json tidak ditemukan." -ForegroundColor Red
    exit 1
}

# 1. Baca Script ID saat ini
$claspObj = Get-Content -LiteralPath $claspJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
Write-Host "Script ID Aktif : $($claspObj.scriptId)" -ForegroundColor Gray

$inputScript = Read-Host "Masukkan URL/Script ID baru (tekan ENTER untuk tetap)"
if ($inputScript -and $inputScript.Trim()) {
    if ($inputScript -match '/projects/([a-zA-Z0-9_-]+)' -or $inputScript -match '/d/([a-zA-Z0-9_-]+)') {
        $newId = $Matches[1]
    } else {
        $newId = $inputScript.Trim()
    }
    $claspObj.scriptId = $newId
    [System.IO.File]::WriteAllText($claspJsonPath, ($claspObj | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Script ID diperbarui ke: $newId" -ForegroundColor Green
}

# 2. Opsional update URL /exec
$inputExec = Read-Host "Masukkan URL Web App /exec baru (tekan ENTER untuk tetap)"
if ($inputExec -and $inputExec.Trim() -match '/exec$') {
    $execUrl = $inputExec.Trim()
    if (Test-Path -LiteralPath $configJsPath) {
        $cfg = Get-Content -LiteralPath $configJsPath -Raw -Encoding UTF8
        $cfg = $cfg -replace "var DEFAULT_WEB_APP_URL = '[^']*';", "var DEFAULT_WEB_APP_URL = '$execUrl';"
        [System.IO.File]::WriteAllText($configJsPath, $cfg, (New-Object System.Text.UTF8Encoding($false)))
    }
    if (Test-Path -LiteralPath $codeGsPath) {
        $gs = Get-Content -LiteralPath $codeGsPath -Raw -Encoding UTF8
        $gs = $gs -replace "var DEFAULT_WEB_APP_URL = '[^']*';", "var DEFAULT_WEB_APP_URL = '$execUrl';"
        [System.IO.File]::WriteAllText($codeGsPath, $gs, (New-Object System.Text.UTF8Encoding($false)))
    }
    Write-Host "DEFAULT_WEB_APP_URL diperbarui ke: $execUrl" -ForegroundColor Green
}

# 3. Push ke Google Apps Script
Write-Host ""
Write-Host "[1/2] Menjalankan clasp push ke Google Apps Script..." -ForegroundColor Yellow
Push-Location -LiteralPath $backendDir
cmd /c "npx --yes @google/clasp push --force"
$pushExit = $LASTEXITCODE
if ($pushExit -eq 0) {
    $deployChoice = Read-Host "Buat / perbarui deployment Web App? (y/N)"
    if ($deployChoice -match '^(y|yes)$') {
        $desc = Read-Host "Deskripsi versi (default: Update SAS)"
        if (-not $desc) { $desc = "Update SAS" }
        cmd /c "npx --yes @google/clasp deploy --description ""$desc"""
    }
}
Pop-Location

# 4. Push ke GitHub
Write-Host ""
Write-Host "[2/2] Sinkronisasi GitHub..." -ForegroundColor Yellow
$defaultRepo = "https://github.com/01dell18-gif/4.-App-SAS-Apps-Script-Github.git"
if (-not (Test-Path -LiteralPath (Join-Path $projectDir ".git"))) {
    git init -b main | Out-Null
    git remote add origin $defaultRepo
}
$msg = Read-Host "Commit message GitHub (kosongkan untuk skip push GitHub)"
if ($msg -and $msg.Trim()) {
    git add .
    git commit -m $msg.Trim()
    git push -u origin main
} else {
    Write-Host "Skip push GitHub." -ForegroundColor Gray
}

Write-Host ""
Write-Host "Selesai!" -ForegroundColor Green
Read-Host "Tekan ENTER untuk keluar"
