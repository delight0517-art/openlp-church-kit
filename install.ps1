param(
    [string]$OpenLpDir = ''
)

$ErrorActionPreference = 'Stop'

# 1. Auto-detect OpenLP installation directory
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
Write-Host "  OpenLP Church Kit v1.1.0 Installer" -ForegroundColor Cyan
Write-Host "  Target: $targetDir" -ForegroundColor Cyan
Write-Host "=================================================" -ForegroundColor Cyan

# 2. Backup Registry before changes (if not already backed up)
$regBackup = Join-Path $targetDir 'openlp_registry_backup.reg'
if (-not (Test-Path -LiteralPath $regBackup)) {
    & reg.exe export 'HKCU\Software\OpenLP\OpenLP' $regBackup /y 2>$null | Out-Null
}

# 3. Copy launcher and UI tools
$srcDir = Join-Path $PSScriptRoot 'src'
$filesToCopy = @('openlp_launcher.ps1', 'openlp_launcher.vbs', 'fade_settings.ps1', '페이드_시간_설정.bat', 'modern_ui.qss', 'onboarding.ps1', 'error_reporter.ps1', '튜토리얼_다시보기.bat', '피드백_보내기.bat')
foreach ($f in $filesToCopy) {
    Copy-Item -LiteralPath (Join-Path $srcDir $f) -Destination (Join-Path $targetDir $f) -Force
}
Write-Host "[1/5] Installed launcher & fade settings tools." -ForegroundColor Green

# 4. Patch display.js (500ms debounce) & display.css (300ms fade variables) with backups
$htmlDir = Join-Path $targetDir 'core\display\html'
$jsPath = Join-Path $htmlDir 'display.js'
$cssPath = Join-Path $htmlDir 'display.css'

if (Test-Path -LiteralPath $jsPath) {
    $bakJs = "$jsPath.bak"
    if (-not (Test-Path -LiteralPath $bakJs)) { Copy-Item -LiteralPath $jsPath -Destination $bakJs }
    $js = Get-Content -LiteralPath $jsPath -Raw -Encoding UTF8
    if ($js -notmatch '_navDebounceMs') {
        $js = $js -replace '_lastRequestAnimationFrameHandle: null,', "_lastRequestAnimationFrameHandle: null,`r`n  _isDisplay: false,`r`n  _navDebounceTimer: null,`r`n  _navDebounceMs: 500,"
        $js = $js -replace 'Display\._doTransitions = isDisplay;', "Display._doTransitions = isDisplay;`r`n    Display._isDisplay = isDisplay;"
        $oldNav = @'
  goToSlide: function (slide) {
    if (Display._slides.hasOwnProperty(slide)) {
      Reveal.slide(0, Display._slides[slide]);
    }
    else {
      Reveal.slide(0, slide);
    }
  },
  /**
   * Go to the next slide in the list
  */
  next: Reveal.nextFragment,
  /**
   * Go to the previous slide in the list
  */
  prev: Reveal.prevFragment,
'@
        $newNav = @'
  _scheduleNav: function (fn) {
    if (!Display._isDisplay) {
      fn();
      return;
    }
    if (Display._navDebounceTimer !== null) {
      clearTimeout(Display._navDebounceTimer);
    }
    Display._navDebounceTimer = setTimeout(function () {
      Display._navDebounceTimer = null;
      fn();
    }, Display._navDebounceMs);
  },
  goToSlide: function (slide) {
    Display._scheduleNav(function () {
      if (Display._slides.hasOwnProperty(slide)) {
        Reveal.slide(0, Display._slides[slide]);
      }
      else {
        Reveal.slide(0, slide);
      }
    });
  },
  next: function () {
    Display._scheduleNav(function () {
      Reveal.nextFragment();
    });
  },
  prev: function () {
    Display._scheduleNav(function () {
      Reveal.prevFragment();
    });
  },
'@
        if ($js.Contains($oldNav)) {
            $js = $js.Replace($oldNav, $newNav)
        }
        [System.IO.File]::WriteAllText($jsPath, $js, [System.Text.UTF8Encoding]::new($false))
    }
}

if (Test-Path -LiteralPath $cssPath) {
    $bakCss = "$cssPath.bak"
    if (-not (Test-Path -LiteralPath $bakCss)) { Copy-Item -LiteralPath $cssPath -Destination $bakCss }
    $css = Get-Content -LiteralPath $cssPath -Raw -Encoding UTF8
    if ($css -notmatch '--openlp-fade-ms') {
        $css = ":root {`r`n  --openlp-fade-ms: 300ms;`r`n  --openlp-fade-half-ms: 150ms;`r`n}`r`n`r`n" + $css
        $css = $css -replace 'transition: opacity 800ms ease-in-out !important;', 'transition: opacity var(--openlp-fade-ms, 300ms) ease-in-out !important;'
        $css = $css -replace 'transition: all 800ms ease-in-out !important;', 'transition: all var(--openlp-fade-ms, 300ms) ease-in-out !important;'
        $css = $css -replace 'transition-delay: (200|400|800)ms;', 'transition-delay: var(--openlp-fade-half-ms, 150ms);'
        $css = $css -replace 'transition-duration: (200|400|800)ms !important;', 'transition-duration: var(--openlp-fade-ms, 300ms) !important;'
        [System.IO.File]::WriteAllText($cssPath, $css, [System.Text.UTF8Encoding]::new($false))
    }
}
Write-Host "[2/5] Configured 0.3s fade & 0.5s navigation debounce." -ForegroundColor Green

# 5. Update default theme font & slide transition if present
$defaultThemeName = [string]([char]0xAE30) + [string]([char]0xBCF8)
$themePath = Join-Path $env:APPDATA ("openlp\data\themes\$defaultThemeName\$defaultThemeName.json")
if (Test-Path -LiteralPath $themePath) {
    $themeBak = "$themePath.bak"
    if (-not (Test-Path -LiteralPath $themeBak)) { Copy-Item -LiteralPath $themePath -Destination $themeBak }
    $themeObj = Get-Content -LiteralPath $themePath -Raw -Encoding UTF8 | ConvertFrom-Json
    $themeObj.font_main_name = 'Noto Sans KR'
    $themeObj.font_footer_name = 'Noto Sans KR'
    $themeObj.display_slide_transition = $true
    $themeJson = $themeObj | ConvertTo-Json -Depth 6 -Compress
    [System.IO.File]::WriteAllText($themePath, $themeJson, [System.Text.UTF8Encoding]::new($false))
}
Write-Host "[3/5] Updated default theme typography & fade transition." -ForegroundColor Green

# 6. Configure Registry (hide startup logo, Korean UI, clean panels, disable COM presentations plugin)
$coreKey = 'HKCU:\Software\OpenLP\OpenLP\core'
$uiKey = 'HKCU:\Software\OpenLP\OpenLP\user interface'
$presKey = 'HKCU:\Software\OpenLP\OpenLP\presentations'

if (Test-Path $coreKey) {
    Set-ItemProperty -Path $coreKey -Name 'logo hide on startup' -Value 'true'
    Set-ItemProperty -Path $coreKey -Name 'language' -Value 'ko'
    Remove-ItemProperty -Path $coreKey -Name 'screens' -ErrorAction SilentlyContinue
}
if (Test-Path $uiKey) {
    Set-ItemProperty -Path $uiKey -Name 'show library' -Value 'true'
    Set-ItemProperty -Path $uiKey -Name 'show service' -Value 'true'
    Set-ItemProperty -Path $uiKey -Name 'show themes' -Value 'false'
    Set-ItemProperty -Path $uiKey -Name 'show projectors' -Value 'false'
    Set-ItemProperty -Path $uiKey -Name 'preview panel' -Value 'true'
    Set-ItemProperty -Path $uiKey -Name 'live panel' -Value 'true'
    Remove-ItemProperty -Path $uiKey -Name 'main window state' -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $uiKey -Name 'main window geometry' -ErrorAction SilentlyContinue
}
if (Test-Path $presKey) {
    $statusProp = Get-ItemProperty -Path $presKey -Name 'status' -ErrorAction SilentlyContinue
    if ($statusProp -and $statusProp.status) {
        $bytes = $statusProp.status
        for ($i = 0; $i -lt $bytes.Length - 3; $i++) {
            if ($bytes[$i] -eq 0x4B -and $bytes[$i+1] -eq 0x00 -and $bytes[$i+2] -eq 0x01 -and $bytes[$i+3] -eq 0x00) {
                $bytes[$i+2] = 0x00
                break
            }
        }
        Set-ItemProperty -Path $presKey -Name 'status' -Value $bytes -Type Binary
    }
    Set-ItemProperty -Path $presKey -Name 'Powerpoint' -Value 2 -Type DWord
    Set-ItemProperty -Path $presKey -Name 'Impress' -Value 0 -Type DWord
}
Write-Host "[4/5] Updated OpenLP Registry settings." -ForegroundColor Green

# 7. Update Desktop Shortcut
$sh = New-Object -ComObject WScript.Shell
$lnkPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'OpenLP.lnk'
$lnk = $sh.CreateShortcut($lnkPath)
$lnk.TargetPath = 'C:\Windows\System32\wscript.exe'
$lnk.Arguments = "`"$(Join-Path $targetDir 'openlp_launcher.vbs')`""
$lnk.WorkingDirectory = $targetDir
$ico = Join-Path $targetDir 'OpenLP.ico'
if (Test-Path -LiteralPath $ico) { $lnk.IconLocation = "$ico,0" }
$lnk.Save()
Write-Host "[5/5] Updated Desktop OpenLP.lnk shortcut." -ForegroundColor Green

Write-Host ""
Write-Host "Installation complete! (OpenLP Church Kit v1.1.0)" -ForegroundColor Cyan
