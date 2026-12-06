$ErrorActionPreference = 'SilentlyContinue'

$env:QT_STYLE_OVERRIDE = 'Fusion'
$env:QT_FONT_DPI = '88'
$env:QT_QPA_PLATFORM = 'windows:fontengine=freetype'

$openLpDir = $PSScriptRoot
$openLpExe = Join-Path $openLpDir 'OpenLP.exe'
$launcherLog = Join-Path $env:APPDATA 'openlp\launcher_debug.log'

function Write-LauncherLog($msg) {
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    Add-Content -LiteralPath $launcherLog -Value "[$ts] $msg" -Encoding UTF8
}

Write-LauncherLog "Launch requested. Args count: $($args.Count)"

$existingOpenLp = Get-Process -Name 'OpenLP' -ErrorAction SilentlyContinue
if ($existingOpenLp) {
    $stuck = $existingOpenLp | Where-Object { [string]::IsNullOrEmpty($_.MainWindowTitle) -or $_.MainWindowTitle -eq 'Error' }
    if ($stuck) {
        Write-LauncherLog "Cleaning $($stuck.Count) stuck/initializing OpenLP process(es) to prevent collision."
        $stuck | Stop-Process -Force
        Start-Sleep -Milliseconds 500
    }
}

if (-not (Get-Process -Name 'OpenLP' -ErrorAction SilentlyContinue)) {
    $orphans = Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Where-Object { [string]::IsNullOrEmpty($_.MainWindowTitle) }
    if ($orphans) {
        Write-LauncherLog "Cleaning $($orphans.Count) orphaned headless POWERPNT process(es)."
        $orphans | Stop-Process -Force
    }
}

if (-not $args -or $args.Count -eq 0) {
    Write-LauncherLog "Starting OpenLP with -l debug (no file args)."
    Start-Process -FilePath $openLpExe -ArgumentList '-l debug' -WorkingDirectory $openLpDir
    exit 0
}

# If a single .osz or .oszl service file is dropped, pass it directly
if ($args.Count -eq 1 -and (Test-Path -LiteralPath $args[0] -PathType Leaf)) {
    $ext = [System.IO.Path]::GetExtension($args[0]).ToLowerInvariant()
    if ($ext -eq '.osz' -or $ext -eq '.oszl') {
        Write-LauncherLog "Starting OpenLP with -l debug and service file: $($args[0])"
        Start-Process -FilePath $openLpExe -ArgumentList "-l debug `"$($args[0])`"" -WorkingDirectory $openLpDir
        exit 0
    }
}

$pptExts = @('.ppt', '.pptx', '.pptm', '.pps', '.ppsx')
$pdfExts = @('.pdf')
$odpExts = @('.odp')
$mediaExts = @('.mp4', '.mov', '.avi', '.mkv', '.wmv', '.m4v', '.webm', '.mp3', '.wav', '.m4a')
$imageExts = @('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.webp')
$allSupported = $pptExts + $pdfExts + $odpExts + $mediaExts + $imageExts

$files = New-Object System.Collections.Generic.List[string]
foreach ($arg in $args) {
    if (Test-Path -LiteralPath $arg -PathType Container) {
        Get-ChildItem -LiteralPath $arg -Recurse -File | Sort-Object FullName | ForEach-Object {
            if ($allSupported -contains $_.Extension.ToLowerInvariant()) {
                $files.Add($_.FullName)
            }
        }
    } elseif (Test-Path -LiteralPath $arg -PathType Leaf) {
        $ext = [System.IO.Path]::GetExtension($arg).ToLowerInvariant()
        if ($allSupported -contains $ext) {
            $files.Add((Resolve-Path -LiteralPath $arg).Path)
        }
    }
}

if ($files.Count -eq 0) {
    Write-LauncherLog "No supported files found in args; starting OpenLP with -l debug."
    Start-Process -FilePath $openLpExe -ArgumentList '-l debug' -WorkingDirectory $openLpDir
    exit 0
}

$defaultTheme = [string]([char]0xAE30) + [string]([char]0xBCF8)
$serviceList = New-Object System.Collections.Generic.List[object]
$serviceList.Add(@{
    openlp_core = @{
        'lite-service' = $true
        'service-theme' = $defaultTheme
    }
})

$cacheRoot = Join-Path $env:LOCALAPPDATA 'OpenLP_SlideCache'
if (-not (Test-Path -LiteralPath $cacheRoot)) {
    New-Item -ItemType Directory -Path $cacheRoot -Force | Out-Null
}

$pptApp = $null
$spawnedPptIds = @()
try {
    foreach ($filePath in $files) {
        $ext = [System.IO.Path]::GetExtension($filePath).ToLowerInvariant()
        $fileName = [System.IO.Path]::GetFileName($filePath)
        $dirPath = [System.IO.Path]::GetDirectoryName($filePath)

        if ($pptExts -contains $ext) {
            $fi = Get-Item -LiteralPath $filePath
            $keyRaw = "$($fi.FullName)|$($fi.Length)|$($fi.LastWriteTimeUtc.Ticks)"
            $sha = [System.Security.Cryptography.SHA256]::Create()
            $hashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($keyRaw))
            $hashHex = ([System.BitConverter]::ToString($hashBytes) -replace '-', '').Substring(0, 16)
            $slideDir = Join-Path $cacheRoot $hashHex

            $existingImgs = @()
            if (Test-Path -LiteralPath $slideDir) {
                $existingImgs = Get-ChildItem -LiteralPath $slideDir -File | Where-Object { $_.Extension -eq '.jpg' -or $_.Extension -eq '.png' } | Sort-Object { [int]($_.BaseName -replace '\D+', '0') }
            }

            if ($existingImgs.Count -eq 0) {
                New-Item -ItemType Directory -Path $slideDir -Force | Out-Null
                if ($null -eq $pptApp) {
                    $beforeIds = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
                    $pptApp = New-Object -ComObject PowerPoint.Application
                    $afterIds = @(Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
                    $spawnedPptIds = @($afterIds | Where-Object { $beforeIds -notcontains $_ })
                }
                Write-LauncherLog "Rendering PPT slides with exact original font fidelity (1280x720 JPG): $fileName"
                $pres = $pptApp.Presentations.Open($filePath, -1, 0, 0)
                $pres.Export($slideDir, 'JPG', 1280, 720)
                $pres.Close()
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null
                $existingImgs = Get-ChildItem -LiteralPath $slideDir -Filter '*.jpg' | Sort-Object { [int]($_.BaseName -replace '\D+', '0') }
            } else {
                Write-LauncherLog "Using cached slides ($($existingImgs.Count)) for: $fileName"
            }

            if ($existingImgs.Count -gt 0) {
                $slideData = @()
                foreach ($img in $existingImgs) {
                    $slideData += @{
                        title = $img.Name
                        path = $img.FullName
                    }
                }
                $serviceList.Add(@{
                    serviceitem = @{
                        header = @{
                            name = 'images'
                            plugin = 'images'
                            theme = -1
                            title = $fileName
                            footer = @()
                            type = 2
                            icon = ':/plugins/plugin_images.png'
                            audit = ''
                            notes = ''
                            from_plugin = $false
                            capabilities = @(9, 2, 1, 7, 17)
                            search = ''
                            data = ''
                            xml_version = $null
                            auto_play_slides_once = $false
                            auto_play_slides_loop = $false
                            timed_slide_interval = 0
                            start_time = 0
                            end_time = 0
                            media_length = 0
                            background_audio = @()
                            theme_overwritten = $false
                            will_auto_start = $false
                            processor = $null
                            metadata = @()
                        }
                        data = $slideData
                    }
                })
            }
        } elseif ($pdfExts -contains $ext -or $odpExts -contains $ext) {
            $proc = if ($pdfExts -contains $ext) { 'Pdf' } else { 'Impress' }
            $serviceList.Add(@{
                serviceitem = @{
                    header = @{
                        name = 'presentations'
                        plugin = 'presentations'
                        theme = -1
                        title = $fileName
                        footer = @()
                        type = 3
                        icon = ':/plugins/plugin_presentations.png'
                        audit = ''
                        notes = ''
                        from_plugin = $false
                        capabilities = @(9, 2, 1, 7, 17, 19)
                        search = ''
                        data = ''
                        xml_version = $null
                        auto_play_slides_once = $false
                        auto_play_slides_loop = $false
                        timed_slide_interval = 0
                        start_time = 0
                        end_time = 0
                        media_length = 0
                        background_audio = @()
                        theme_overwritten = $false
                        will_auto_start = $false
                        processor = $proc
                        metadata = @()
                    }
                    data = @(
                        @{
                            title = $fileName
                            path = $dirPath
                            image = ''
                            display_title = $fileName
                            notes = ''
                        }
                    )
                }
            })
        } elseif ($mediaExts -contains $ext) {
            $serviceList.Add(@{
                serviceitem = @{
                    header = @{
                        name = 'media'
                        plugin = 'media'
                        theme = -1
                        title = $fileName
                        footer = @()
                        type = 3
                        icon = ':/plugins/plugin_media.png'
                        audit = ''
                        notes = ''
                        from_plugin = $false
                        capabilities = @(12, 16, 17, 4, 21)
                        search = ''
                        data = ''
                        xml_version = $null
                        auto_play_slides_once = $false
                        auto_play_slides_loop = $false
                        timed_slide_interval = 0
                        start_time = 0
                        end_time = 0
                        media_length = 0
                        background_audio = @()
                        theme_overwritten = $false
                        will_auto_start = $false
                        processor = 'VLC'
                        metadata = @()
                    }
                    data = @(
                        @{
                            title = $fileName
                            path = $dirPath
                            image = ''
                        }
                    )
                }
            })
        } elseif ($imageExts -contains $ext) {
            $serviceList.Add(@{
                serviceitem = @{
                    header = @{
                        name = 'images'
                        plugin = 'images'
                        theme = -1
                        title = $fileName
                        footer = @()
                        type = 2
                        icon = ':/plugins/plugin_images.png'
                        audit = ''
                        notes = ''
                        from_plugin = $false
                        capabilities = @(9, 2, 1, 7, 17)
                        search = ''
                        data = ''
                        xml_version = $null
                        auto_play_slides_once = $false
                        auto_play_slides_loop = $false
                        timed_slide_interval = 0
                        start_time = 0
                        end_time = 0
                        media_length = 0
                        background_audio = @()
                        theme_overwritten = $false
                        will_auto_start = $false
                        processor = $null
                        metadata = @()
                    }
                    data = @(
                        @{
                            title = $fileName
                            path = $filePath
                        }
                    )
                }
            })
        }
    }
} finally {
    if ($null -ne $pptApp) {
        try { $pptApp.Quit() } catch {}
        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pptApp) | Out-Null } catch {}
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        Start-Sleep -Milliseconds 500
        foreach ($sid in $spawnedPptIds) {
            $sp = Get-Process -Id $sid -ErrorAction SilentlyContinue
            if ($sp -and [string]::IsNullOrEmpty($sp.MainWindowTitle)) {
                Stop-Process -Id $sid -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

$osjJson = $serviceList | ConvertTo-Json -Depth 8
$workDir = Join-Path $env:TEMP 'openlp_drop_work'
if (Test-Path -LiteralPath $workDir) { Remove-Item -LiteralPath $workDir -Recurse -Force }
New-Item -ItemType Directory -Path $workDir -Force | Out-Null
[System.IO.File]::WriteAllText((Join-Path $workDir 'service_data.osj'), $osjJson, [System.Text.UTF8Encoding]::new($false))

$oszlPath = Join-Path $env:TEMP 'openlp_drop_service.oszl'
if (Test-Path -LiteralPath $oszlPath) { Remove-Item -LiteralPath $oszlPath -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($workDir, $oszlPath)

Write-LauncherLog "Starting OpenLP with -l debug and generated service ($($files.Count) item(s)): $oszlPath"
Start-Process -FilePath $openLpExe -ArgumentList "-l debug `"$oszlPath`"" -WorkingDirectory $openLpDir
