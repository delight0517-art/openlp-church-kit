$ErrorActionPreference = 'Stop'

$repoRaw = 'https://raw.githubusercontent.com/delight0517-art/openlp-church-kit/main'
$releaseExe = "$repoRaw/dist/OpenLP-Church-Kit-Setup.exe"
$versionUrl = "$repoRaw/VERSION"
$localVersionFile = Join-Path $PSScriptRoot 'VERSION'

$localVer = '0.0.0'
if (Test-Path -LiteralPath $localVersionFile) {
    $localVer = (Get-Content -LiteralPath $localVersionFile -Raw).Trim()
}

Write-Host "[OpenLP Church Kit] Auto Update 확인 중..." -ForegroundColor Cyan
Write-Host "현재 버전: v$localVer"

try {
    $remoteVer = (Invoke-RestMethod -Uri $versionUrl -UseBasicParsing -TimeoutSec 10).ToString().Trim()
    Write-Host "최신 버전: v$remoteVer"
} catch {
    Write-Host "업데이트 서버에 연결하지 못했습니다: $($_.Exception.Message)" -ForegroundColor Yellow
    exit 1
}

if ([version]$remoteVer -le [version]$localVer) {
    Write-Host "이미 최신 버전(v$localVer)을 사용 중입니다." -ForegroundColor Green
    exit 0
}

$tmpExe = Join-Path $env:TEMP "OpenLP-Church-Kit-Setup-v$remoteVer.exe"
Write-Host "새 버전(v$remoteVer) 다운로드 중..." -ForegroundColor Cyan
Invoke-WebRequest -Uri $releaseExe -OutFile $tmpExe -UseBasicParsing

Write-Host "설치 마법사를 실행합니다: $tmpExe" -ForegroundColor Green
Start-Process -FilePath $tmpExe
