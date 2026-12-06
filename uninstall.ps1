param(
    [string]$OpenLpDir = ''
)

$ErrorActionPreference = 'Stop'

$candidates = @(
    $OpenLpDir,
    (Join-Path $env:USERPROFILE 'OpenLP'),
    (Join-Path $env:LOCALAPPDATA 'Programs\OpenLP'),
    'C:\Program Files\OpenLP',
    'C:\Program Files (x86)\OpenLP'
) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

$targetDir = $null
foreach ($c in $candidates) {
    if (Test-Path -LiteralPath (Join-Path $c 'OpenLP.exe')) {
        $targetDir = $c
        break
    }
}

if (-not $targetDir) {
    Write-Host "OpenLP.exe not found automatically." -ForegroundColor Yellow
    $manual = Read-Host "Enter your OpenLP installation folder path (e.g. C:\Users\user\OpenLP)"
    if (Test-Path -LiteralPath (Join-Path $manual 'OpenLP.exe')) {
        $targetDir = $manual
    } else {
        throw "OpenLP.exe not found in '$manual'."
    }
}

Write-Host "=================================================" -ForegroundColor Cyan
Write-Host "  OpenLP Church Kit v1.1.0 Uninstaller" -ForegroundColor Cyan
Write-Host "  Target: $targetDir" -ForegroundColor Cyan
Write-Host "=================================================" -ForegroundColor Cyan

# 1. Restore display.js & display.css backups
$htmlDir = Join-Path $targetDir 'core\display\html'
foreach ($f in @('display.js', 'display.css')) {
    $p = Join-Path $htmlDir $f
    $bak = "$p.bak"
    if (Test-Path -LiteralPath $bak) {
        Move-Item -LiteralPath $bak -Destination $p -Force
    }
}

# 2. Restore theme backup if present
$defaultThemeName = [string]([char]0xAE30) + [string]([char]0xBCF8)
$themePath = Join-Path $env:APPDATA ("openlp\data\themes\$defaultThemeName\$defaultThemeName.json")
$themeBak = "$themePath.bak"
if (Test-Path -LiteralPath $themeBak) {
    Move-Item -LiteralPath $themeBak -Destination $themePath -Force
}
Write-Host "[1/5] Restored original display & theme backups." -ForegroundColor Green

# 3. Remove installed helper files
$helperFiles = @('openlp_launcher.ps1', 'openlp_launcher.vbs', 'fade_settings.ps1', '페이드_시간_설정.bat', 'modern_ui.qss')
foreach ($f in $helperFiles) {
    $fp = Join-Path $targetDir $f
    if (Test-Path -LiteralPath $fp) {
        Remove-Item -LiteralPath $fp -Force
    }
}
Write-Host "[2/5] Removed Church Kit helper scripts." -ForegroundColor Green

# 4. Restore Registry backup or re-enable presentations plugin
$regBackup = Join-Path $targetDir 'openlp_registry_backup.reg'
if (Test-Path -LiteralPath $regBackup) {
    & reg.exe import $regBackup 2>$null | Out-Null
    Remove-Item -LiteralPath $regBackup -Force
} else {
    $presKey = 'HKCU:\Software\OpenLP\OpenLP\presentations'
    if (Test-Path $presKey) {
        $statusProp = Get-ItemProperty -Path $presKey -Name 'status' -ErrorAction SilentlyContinue
        if ($statusProp -and $statusProp.status) {
            $bytes = $statusProp.status
            for ($i = 0; $i -lt $bytes.Length - 3; $i++) {
                if ($bytes[$i] -eq 0x4B -and $bytes[$i+1] -eq 0x00 -and $bytes[$i+2] -eq 0x00 -and $bytes[$i+3] -eq 0x00) {
                    $bytes[$i+2] = 0x01
                    break
                }
            }
            Set-ItemProperty -Path $presKey -Name 'status' -Value $bytes -Type Binary
        }
    }
}
Write-Host "[3/5] Restored OpenLP Registry settings." -ForegroundColor Green

# 5. Clean slide cache
$cacheRoot = Join-Path $env:LOCALAPPDATA 'OpenLP_SlideCache'
if (Test-Path -LiteralPath $cacheRoot) {
    Remove-Item -LiteralPath $cacheRoot -Recurse -Force
}
Write-Host "[4/5] Cleaned slide cache." -ForegroundColor Green

# 6. Restore Desktop shortcut
$sh = New-Object -ComObject WScript.Shell
$lnkPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'OpenLP.lnk'
$lnk = $sh.CreateShortcut($lnkPath)
$lnk.TargetPath = Join-Path $targetDir 'OpenLP.exe'
$lnk.Arguments = ''
$lnk.WorkingDirectory = $targetDir
$ico = Join-Path $targetDir 'OpenLP.ico'
if (Test-Path -LiteralPath $ico) { $lnk.IconLocation = "$ico,0" }
$lnk.Save()
Write-Host "[5/5] Restored Desktop OpenLP.lnk shortcut." -ForegroundColor Green

Write-Host ""
Write-Host "Uninstall complete! OpenLP restored to original state." -ForegroundColor Cyan
