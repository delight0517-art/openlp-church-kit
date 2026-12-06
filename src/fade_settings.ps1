$cssPath = Join-Path $PSScriptRoot 'core\display\html\display.css'
$jsPath = Join-Path $PSScriptRoot 'core\display\html\display.js'

$css = Get-Content -LiteralPath $cssPath -Raw -Encoding UTF8
$js = Get-Content -LiteralPath $jsPath -Raw -Encoding UTF8

$curFadeMs = 300
if ($css -match '--openlp-fade-ms:\s*(\d+)ms') { $curFadeMs = [int]$matches[1] }
$curDebounceMs = 500
if ($js -match '_navDebounceMs:\s*(\d+)') { $curDebounceMs = [int]$matches[1] }

Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  OpenLP Fade & Navigation Delay Settings" -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ("Current Fade In/Out : {0} s ({1} ms)" -f ($curFadeMs / 1000.0), $curFadeMs)
Write-Host ("Current Nav Debounce: {0} s ({1} ms)" -f ($curDebounceMs / 1000.0), $curDebounceMs)
Write-Host ""

$fadeInput = Read-Host "Enter Fade In/Out seconds (e.g. 0.3, Enter to keep current)"
if (-not [string]::IsNullOrWhiteSpace($fadeInput)) {
    $val = 0.0
    if ([double]::TryParse($fadeInput, [ref]$val) -and $val -ge 0 -and $val -le 10) {
        $newFadeMs = [int][Math]::Round($val * 1000)
        $newHalfMs = [int][Math]::Round($newFadeMs / 2.0)
        $css = $css -replace '--openlp-fade-ms:\s*\d+ms', "--openlp-fade-ms: ${newFadeMs}ms"
        $css = $css -replace '--openlp-fade-half-ms:\s*\d+ms', "--openlp-fade-half-ms: ${newHalfMs}ms"
        [System.IO.File]::WriteAllText($cssPath, $css, [System.Text.UTF8Encoding]::new($false))
        Write-Host "-> Fade updated to ${val}s (${newFadeMs}ms)" -ForegroundColor Green
    } else {
        Write-Host "Invalid value. Kept current fade." -ForegroundColor Yellow
    }
}

$debInput = Read-Host "Enter Navigation Debounce seconds (e.g. 0.5, Enter to keep current)"
if (-not [string]::IsNullOrWhiteSpace($debInput)) {
    $val2 = 0.0
    if ([double]::TryParse($debInput, [ref]$val2) -and $val2 -ge 0 -and $val2 -le 10) {
        $newDebMs = [int][Math]::Round($val2 * 1000)
        $js = $js -replace '_navDebounceMs:\s*\d+', "_navDebounceMs: $newDebMs"
        [System.IO.File]::WriteAllText($jsPath, $js, [System.Text.UTF8Encoding]::new($false))
        Write-Host "-> Navigation debounce updated to ${val2}s (${newDebMs}ms)" -ForegroundColor Green
    } else {
        Write-Host "Invalid value. Kept current debounce." -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "Done! Restart OpenLP to apply changes." -ForegroundColor Cyan
Start-Sleep -Seconds 2
