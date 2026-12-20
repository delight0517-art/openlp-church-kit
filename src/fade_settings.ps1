$cssPath = 'C:\Users\user\OpenLP\core\display\html\display.css'
$jsPath = 'C:\Users\user\OpenLP\core\display\html\display.js'

$css = Get-Content -LiteralPath $cssPath -Raw -Encoding UTF8
$js = Get-Content -LiteralPath $jsPath -Raw -Encoding UTF8

$curFadeMs = 300
if ($css -match '--openlp-fade-ms:\s*(\d+)ms') { $curFadeMs = [int]$matches[1] }
$curDebounceMs = 500
if ($js -match '_navDebounceMs:\s*(\d+)') { $curDebounceMs = [int]$matches[1] }

$modeLabel = if ($curDebounceMs -gt 0) { "ON - Rapid-Skip Protection ($($curDebounceMs / 1000.0) s / ${curDebounceMs} ms)" } else { "OFF - Instant Mode (0 ms)" }

Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  OpenLP Fade & Rapid-Skip Mode Settings" -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ("Current Fade In/Out  : {0} s ({1} ms)" -f ($curFadeMs / 1000.0), $curFadeMs)
Write-Host ("Current Rapid-Skip   : {0}" -f $modeLabel)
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

Write-Host "Rapid-Skip Mode (skip slides changing within 0.5s on fullscreen):" -ForegroundColor White
Write-Host "  [1] ON  (0.5s debounce - recommended for rapid arrow/space/PPT skipping)"
Write-Host "  [2] OFF (0s instant - switch fullscreen immediately on every press)"
Write-Host "  [Or enter custom seconds, e.g. 0.3, Enter to keep current]"
$debInput = Read-Host "Select mode or seconds"
if (-not [string]::IsNullOrWhiteSpace($debInput)) {
    $trimmed = $debInput.Trim()
    $newDebMs = $null
    if ($trimmed -eq '1') {
        $newDebMs = 500
    } elseif ($trimmed -eq '2') {
        $newDebMs = 0
    } else {
        $val2 = 0.0
        if ([double]::TryParse($trimmed, [ref]$val2) -and $val2 -ge 0 -and $val2 -le 10) {
            $newDebMs = [int][Math]::Round($val2 * 1000)
        }
    }
    if ($null -ne $newDebMs) {
        $js = $js -replace '_navDebounceMs:\s*\d+', "_navDebounceMs: $newDebMs"
        [System.IO.File]::WriteAllText($jsPath, $js, [System.Text.UTF8Encoding]::new($false))
        $newLabel = if ($newDebMs -gt 0) { "ON ($($newDebMs / 1000.0)s / ${newDebMs}ms)" } else { "OFF (0ms instant)" }
        Write-Host "-> Rapid-Skip Mode updated to: $newLabel" -ForegroundColor Green
    } else {
        Write-Host "Invalid value. Kept current mode." -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "Done! Restart OpenLP to apply changes." -ForegroundColor Cyan
Start-Sleep -Seconds 2
