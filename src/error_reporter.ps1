param(
    [switch]$SendPending,
    [switch]$ShowFeedback,
    [string]$ErrorMessage = '',
    [string]$ErrorContext = ''
)

$script:OnAirAppName = 'OnAir Worship'
$script:OnAirDataDir = Join-Path $env:APPDATA 'openlp'
$script:OnAirReportsDir = Join-Path $script:OnAirDataDir 'reports'
$script:OnAirConfigPath = Join-Path $script:OnAirDataDir 'onair_config.json'
$script:OnAirVersion = '1.2.0'

try {
    $verFile = Join-Path (Split-Path -Parent $PSScriptRoot) 'VERSION'
    if (Test-Path -LiteralPath $verFile) {
        $script:OnAirVersion = (Get-Content -LiteralPath $verFile -Raw -Encoding UTF8).Trim()
    }
} catch {}

function Ensure-OnAirDirs {
    try {
        if (-not (Test-Path -LiteralPath $script:OnAirDataDir)) {
            New-Item -ItemType Directory -Path $script:OnAirDataDir -Force | Out-Null
        }
        if (-not (Test-Path -LiteralPath $script:OnAirReportsDir)) {
            New-Item -ItemType Directory -Path $script:OnAirReportsDir -Force | Out-Null
        }
    } catch {}
}

function Protect-OnAirText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $clean = $Text
    try {
        if (-not [string]::IsNullOrEmpty($env:USERPROFILE)) {
            $clean = $clean.Replace($env:USERPROFILE, '%USERPROFILE%')
        }
        if (-not [string]::IsNullOrEmpty($env:USERNAME)) {
            $clean = $clean -replace [regex]::Escape($env:USERNAME), '<USER>'
        }
        # Mask email addresses
        $clean = $clean -replace '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}', '<EMAIL>'
        # Mask common token/key patterns
        $clean = $clean -replace '(?i)(token|apikey|api_key|password|secret)\s*[:=]\s*\S+', '$1=<REDACTED>'
    } catch {}
    return $clean
}

function Get-OnAirReportEndpoint {
    try {
        if (-not [string]::IsNullOrWhiteSpace($env:ONAIR_REPORT_URL)) {
            return $env:ONAIR_REPORT_URL.Trim()
        }
        if (Test-Path -LiteralPath $script:OnAirConfigPath) {
            $cfg = Get-Content -LiteralPath $script:OnAirConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($cfg -and -not [string]::IsNullOrWhiteSpace($cfg.reportEndpoint)) {
                return ([string]$cfg.reportEndpoint).Trim()
            }
        }
    } catch {}
    return ''
}

function Get-OnAirRecentLogTail {
    param([int]$Lines = 40)
    $logPath = Join-Path $script:OnAirDataDir 'launcher_debug.log'
    if (-not (Test-Path -LiteralPath $logPath)) { return '' }
    try {
        $tail = Get-Content -LiteralPath $logPath -Tail $Lines -Encoding UTF8 -ErrorAction Stop
        return (Protect-OnAirText ($tail -join "`n"))
    } catch {
        return ''
    }
}

function Send-OnAirReport {
    param(
        [ValidateSet('error', 'feedback')]
        [string]$Type = 'error',
        [string]$Message = '',
        [string]$Context = '',
        [string]$Category = 'general',
        [switch]$IncludeLog
    )

    Ensure-OnAirDirs

    $osInfo = ''
    try {
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
        $osInfo = "$($os.Caption) ($($os.Version))"
    } catch {
        $osInfo = [System.Environment]::OSVersion.VersionString
    }

    $payload = [ordered]@{
        app        = $script:OnAirAppName
        version    = $script:OnAirVersion
        type       = $Type
        category   = $Category
        timestamp  = (Get-Date).ToUniversalTime().ToString('o')
        os         = $osInfo
        psVersion  = $PSVersionTable.PSVersion.ToString()
        context    = (Protect-OnAirText $Context)
        message    = (Protect-OnAirText $Message)
    }

    if ($IncludeLog) {
        $payload['logTail'] = Get-OnAirRecentLogTail -Lines 40
    }

    $json = $payload | ConvertTo-Json -Depth 5 -Compress
    $endpoint = Get-OnAirReportEndpoint
    $sent = $false

    if (-not [string]::IsNullOrWhiteSpace($endpoint)) {
        try {
            $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($json)
            Invoke-RestMethod -Uri $endpoint -Method Post -ContentType 'application/json; charset=utf-8' -Body $bodyBytes -TimeoutSec 5 -ErrorAction Stop | Out-Null
            $sent = $true
        } catch {
            $sent = $false
        }
    }

    # Always keep a safe local backup (or pending queue if not sent)
    try {
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss_fff'
        $suffix = if ($sent) { 'sent' } else { 'local' }
        $fileName = "${Type}_${stamp}_${suffix}.json"
        $outPath = Join-Path $script:OnAirReportsDir $fileName
        Set-Content -LiteralPath $outPath -Value ($payload | ConvertTo-Json -Depth 5) -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch {}

    return [PSCustomObject]@{
        Sent     = $sent
        Endpoint = $endpoint
        BackupDir = $script:OnAirReportsDir
    }
}

function Show-FeedbackDialog {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'OnAir Worship - 피드백 / 오류 보내기'
    $form.Size = New-Object System.Drawing.Size(500, 420)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(250, 248, 245)
    $form.Font = New-Object System.Drawing.Font('Malgun Gothic', 9.5)

    $titleLbl = New-Object System.Windows.Forms.Label
    $titleLbl.Text = '불편한 점이나 개선 아이디어를 알려주세요'
    $titleLbl.Font = New-Object System.Drawing.Font('Malgun Gothic', 12, [System.Drawing.FontStyle]::Bold)
    $titleLbl.ForeColor = [System.Drawing.Color]::FromArgb(29, 78, 216)
    $titleLbl.Location = New-Object System.Drawing.Point(20, 18)
    $titleLbl.Size = New-Object System.Drawing.Size(445, 28)
    $form.Controls.Add($titleLbl)

    $catLbl = New-Object System.Windows.Forms.Label
    $catLbl.Text = '분류'
    $catLbl.Location = New-Object System.Drawing.Point(20, 56)
    $catLbl.Size = New-Object System.Drawing.Size(60, 22)
    $form.Controls.Add($catLbl)

    $catBox = New-Object System.Windows.Forms.ComboBox
    $catBox.DropDownStyle = 'DropDownList'
    $catBox.Location = New-Object System.Drawing.Point(80, 54)
    $catBox.Size = New-Object System.Drawing.Size(180, 26)
    [void]$catBox.Items.Add('불편한 점 / 버그')
    [void]$catBox.Items.Add('기능 개선 제안')
    [void]$catBox.Items.Add('사용법 문의')
    [void]$catBox.Items.Add('기타')
    $catBox.SelectedIndex = 0
    $form.Controls.Add($catBox)

    $msgLbl = New-Object System.Windows.Forms.Label
    $msgLbl.Text = '내용 (개인정보는 입력하지 마세요)'
    $msgLbl.Location = New-Object System.Drawing.Point(20, 92)
    $msgLbl.Size = New-Object System.Drawing.Size(300, 22)
    $form.Controls.Add($msgLbl)

    $msgBox = New-Object System.Windows.Forms.TextBox
    $msgBox.Multiline = $true
    $msgBox.ScrollBars = 'Vertical'
    $msgBox.Location = New-Object System.Drawing.Point(20, 118)
    $msgBox.Size = New-Object System.Drawing.Size(445, 160)
    $form.Controls.Add($msgBox)

    $chkLog = New-Object System.Windows.Forms.CheckBox
    $chkLog.Text = '최근 실행 로그 함께 첨부 (경로/사용자명 자동 익명화)'
    $chkLog.Checked = $true
    $chkLog.Location = New-Object System.Drawing.Point(20, 290)
    $chkLog.Size = New-Object System.Drawing.Size(445, 24)
    $form.Controls.Add($chkLog)

    $btnSend = New-Object System.Windows.Forms.Button
    $btnSend.Text = '보내기'
    $btnSend.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $btnSend.ForeColor = [System.Drawing.Color]::White
    $btnSend.FlatStyle = 'Flat'
    $btnSend.FlatAppearance.BorderSize = 0
    $btnSend.Location = New-Object System.Drawing.Point(265, 330)
    $btnSend.Size = New-Object System.Drawing.Size(100, 34)
    $form.Controls.Add($btnSend)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = '닫기'
    $btnCancel.FlatStyle = 'Flat'
    $btnCancel.Location = New-Object System.Drawing.Point(375, 330)
    $btnCancel.Size = New-Object System.Drawing.Size(90, 34)
    $btnCancel.Add_Click({ $form.Close() })
    $form.Controls.Add($btnCancel)

    $btnSend.Add_Click({
        $text = $msgBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            [System.Windows.Forms.MessageBox]::Show('내용을 입력해 주세요.', 'OnAir Worship', 'OK', 'Warning') | Out-Null
            return
        }
        $btnSend.Enabled = $false
        $btnSend.Text = '전송 중...'
        $res = Send-OnAirReport -Type 'feedback' -Category ([string]$catBox.SelectedItem) -Message $text -Context 'In-app feedback dialog' -IncludeLog:$chkLog.Checked
        if ($res.Sent) {
            [System.Windows.Forms.MessageBox]::Show('소중한 피드백을 전송했습니다. 감사합니다!', 'OnAir Worship', 'OK', 'Information') | Out-Null
        } else {
            [System.Windows.Forms.MessageBox]::Show("오프라인 또는 전송 서버 미설정으로 로컬에 안전하게 저장되었습니다.`n경로: $($res.BackupDir)", 'OnAir Worship', 'OK', 'Information') | Out-Null
        }
        $form.Close()
    })

    [void]$form.ShowDialog()
}

# Direct invocation support
if ($MyInvocation.InvocationName -ne '.') {
    if ($ShowFeedback) {
        Show-FeedbackDialog
    } elseif (-not [string]::IsNullOrWhiteSpace($ErrorMessage)) {
        Send-OnAirReport -Type 'error' -Message $ErrorMessage -Context $ErrorContext -IncludeLog | Out-Null
    }
}
