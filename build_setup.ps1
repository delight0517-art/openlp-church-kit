$ErrorActionPreference = 'Stop'

$root = $PSScriptRoot
$distDir = Join-Path $root 'dist'
$stageDir = Join-Path $distDir 'stage'

if (Test-Path -LiteralPath $distDir) { Remove-Item -LiteralPath $distDir -Recurse -Force }
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

Copy-Item -LiteralPath (Join-Path $root 'install.ps1') -Destination (Join-Path $stageDir 'install.ps1') -Force
Copy-Item -LiteralPath (Join-Path $root 'uninstall.ps1') -Destination (Join-Path $stageDir 'uninstall.ps1') -Force
Copy-Item -LiteralPath (Join-Path $root 'update.ps1') -Destination (Join-Path $stageDir 'update.ps1') -Force
Copy-Item -LiteralPath (Join-Path $root '업데이트_확인.bat') -Destination (Join-Path $stageDir '업데이트_확인.bat') -Force
Copy-Item -LiteralPath (Join-Path $root 'VERSION') -Destination (Join-Path $stageDir 'VERSION') -Force
Copy-Item -LiteralPath (Join-Path $root 'src') -Destination (Join-Path $stageDir 'src') -Recurse -Force

$payloadZip = Join-Path $distDir 'payload.zip'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $payloadZip)
Remove-Item -LiteralPath $stageDir -Recurse -Force

$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) {
    throw "csc.exe not found at $csc"
}

$outExe = Join-Path $distDir 'OpenLP-Church-Kit-Setup.exe'
$installerCs = Join-Path $root 'Installer.cs'

& $csc /nologo /target:winexe /optimize+ `
    /r:System.Windows.Forms.dll `
    /r:System.Drawing.dll `
    /r:System.IO.Compression.dll `
    /r:System.IO.Compression.FileSystem.dll `
    "/resource:$payloadZip,OpenLPChurchKit.payload.zip" `
    "/out:$outExe" `
    $installerCs

if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $outExe)) {
    throw "Failed to compile OpenLP-Church-Kit-Setup.exe"
}

Get-Item -LiteralPath $outExe | Select-Object FullName, Length
