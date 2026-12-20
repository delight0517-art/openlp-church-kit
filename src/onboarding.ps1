param(
    [switch]$ForceShow,
    [string]$LauncherPath = ''
)

$script:StateDir = Join-Path $env:APPDATA 'openlp'
$script:StatePath = Join-Path $script:StateDir 'onboarding_state.json'
$script:DroppedFile = ''

function Get-OnboardingState {
    if (-not (Test-Path -LiteralPath $script:StatePath)) {
        return @{
            completed     = $false
            dontShowAgain = $false
            version       = '1.2.0'
        }
    }
    try {
        $obj = Get-Content -LiteralPath $script:StatePath -Raw -Encoding UTF8 | ConvertFrom-Json
        return @{
            completed     = [bool]$obj.completed
            dontShowAgain = [bool]$obj.dontShowAgain
            version       = [string]$obj.version
        }
    } catch {
        return @{
            completed     = $false
            dontShowAgain = $false
            version       = '1.2.0'
        }
    }
}

function Save-OnboardingState {
    param(
        [bool]$Completed,
        [bool]$DontShowAgain
    )
    try {
        if (-not (Test-Path -LiteralPath $script:StateDir)) {
            New-Item -ItemType Directory -Path $script:StateDir -Force | Out-Null
        }
        $state = [ordered]@{
            completed     = $Completed
            dontShowAgain = $DontShowAgain
            version       = '1.2.0'
            updatedAt     = (Get-Date).ToUniversalTime().ToString('o')
        }
        Set-Content -LiteralPath $script:StatePath -Value ($state | ConvertTo-Json) -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch {}
}

function Show-OnboardingWizard {
    param([string]$Launcher = '')

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $supportedExts = @('.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.pdf', '.odp')

    $steps = @(
        @{
            badge = 'STEP 1 / 5'
            title = '먼저 PPT 파일을 여기로 끌어다 놓아 보세요!'
            body  = "설교나 찬양 PPT(.pptx, .ppt, .pdf)를 아래 점선 상자에 드래그 앤 드롭하면`n예배에 바로 쓸 수 있도록 안전하게 변환해서 열어 드립니다.`n`n(지금 파일이 없다면 '다음' 버튼을 눌러 미리 둘러볼 수 있습니다.)"
        },
        @{
            badge = 'STEP 2 / 5'
            title = '슬라이드 선택하기'
            body  = "OpenLP가 열리면 왼쪽 [서비스 목록]에 방금 넣은 PPT 항목이 추가됩니다.`n`n송출할 PPT 항목을 클릭하면 가운데 미리보기 창에 모든 슬라이드가`n한눈에 표시됩니다."
        },
        @{
            badge = 'STEP 3 / 5'
            title = '화면에 송출하기'
            body  = "원하는 슬라이드를 더블클릭하거나 [Enter] 키를 누르면`n예배당 프로젝터/스크린(라이브 화면)에 즉시 송출됩니다.`n`n전환 시 부드러운 페이드 효과가 자동으로 적용됩니다."
        },
        @{
            badge = 'STEP 4 / 5'
            title = '다음 슬라이드로 넘기기'
            body  = "예배 중에는 키보드 화살표(↓ / ↑), [Space], 또는 [PageDown] 키로`n슬라이드를 자연스럽게 넘길 수 있습니다.`n`n빠르게 연속 입력해도 화면이 깜빡이지 않도록 디바운스가 보호합니다."
        },
        @{
            badge = 'STEP 5 / 5'
            title = '준비 완료! 이제 바로 시작해 보세요'
            body  = "언제든지 OpenLP 폴더의 [튜토리얼_다시보기.bat]로 이 안내를 다시 열 수 있으며,`n불편한 점이나 오류는 [피드백_보내기.bat]으로 간편하게 알려주세요.`n`n은혜로운 예배 방송이 되길 응원합니다!"
        }
    )

    $script:CurrentStep = 0

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'OnAir Worship - 첫 실행 가이드'
    $form.Size = New-Object System.Drawing.Size(580, 440)
    $form.StartPosition = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.BackColor = [System.Drawing.Color]::FromArgb(250, 248, 245)
    $form.Font = New-Object System.Drawing.Font('Malgun Gothic', 9.5)
    $form.AllowDrop = $true

    $badgeLbl = New-Object System.Windows.Forms.Label
    $badgeLbl.Font = New-Object System.Drawing.Font('Malgun Gothic', 8.5, [System.Drawing.FontStyle]::Bold)
    $badgeLbl.ForeColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $badgeLbl.BackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $badgeLbl.TextAlign = 'MiddleCenter'
    $badgeLbl.Location = New-Object System.Drawing.Point(28, 24)
    $badgeLbl.Size = New-Object System.Drawing.Size(96, 24)
    $form.Controls.Add($badgeLbl)

    $titleLbl = New-Object System.Windows.Forms.Label
    $titleLbl.Font = New-Object System.Drawing.Font('Malgun Gothic', 13.5, [System.Drawing.FontStyle]::Bold)
    $titleLbl.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $titleLbl.Location = New-Object System.Drawing.Point(28, 58)
    $titleLbl.Size = New-Object System.Drawing.Size(510, 34)
    $form.Controls.Add($titleLbl)

    $bodyLbl = New-Object System.Windows.Forms.Label
    $bodyLbl.Font = New-Object System.Drawing.Font('Malgun Gothic', 9.75)
    $bodyLbl.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $bodyLbl.Location = New-Object System.Drawing.Point(28, 98)
    $bodyLbl.Size = New-Object System.Drawing.Size(510, 96)
    $form.Controls.Add($bodyLbl)

    # Interactive Drop Zone (visible on Step 1)
    $dropPanel = New-Object System.Windows.Forms.Panel
    $dropPanel.Location = New-Object System.Drawing.Point(28, 200)
    $dropPanel.Size = New-Object System.Drawing.Size(510, 120)
    $dropPanel.BackColor = [System.Drawing.Color]::FromArgb(255, 255, 255)
    $dropPanel.BorderStyle = 'FixedSingle'
    $dropPanel.AllowDrop = $true
    $form.Controls.Add($dropPanel)

    $dropLbl = New-Object System.Windows.Forms.Label
    $dropLbl.Text = "여기에 PPT / PDF 파일을 끌어다 놓으세요`n(.pptx, .ppt, .pptm, .ppsx, .pdf)"
    $dropLbl.TextAlign = 'MiddleCenter'
    $dropLbl.ForeColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $dropLbl.Font = New-Object System.Drawing.Font('Malgun Gothic', 10.5, [System.Drawing.FontStyle]::Bold)
    $dropLbl.Dock = 'Fill'
    $dropLbl.AllowDrop = $true
    $dropPanel.Controls.Add($dropLbl)

    $handleDragEnter = {
        param($sender, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
            $dropPanel.BackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
        }
    }

    $handleDragLeave = {
        $dropPanel.BackColor = [System.Drawing.Color]::FromArgb(255, 255, 255)
    }

    $handleDragDrop = {
        param($sender, $e)
        $dropPanel.BackColor = [System.Drawing.Color]::FromArgb(255, 255, 255)
        $files = $e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        if ($files -and $files.Length -gt 0) {
            $first = [string]$files[0]
            $ext = [System.IO.Path]::GetExtension($first).ToLowerInvariant()
            if ($supportedExts -contains $ext) {
                $script:DroppedFile = $first
                $fileName = [System.IO.Path]::GetFileName($first)
                $dropLbl.Text = "파일을 받았습니다: $fileName`n잠시 후 다음 단계로 이동합니다!"
                $dropLbl.ForeColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
                $script:CurrentStep = 1
                Update-StepUI
            } else {
                [System.Windows.Forms.MessageBox]::Show("지원하지 않는 파일 형식입니다.`nPPT 또는 PDF 파일을 놓아 주세요.", 'OnAir Worship', 'OK', 'Information') | Out-Null
            }
        }
    }

    $dropPanel.Add_DragEnter($handleDragEnter)
    $dropPanel.Add_DragLeave($handleDragLeave)
    $dropPanel.Add_DragDrop($handleDragDrop)
    $dropLbl.Add_DragEnter($handleDragEnter)
    $dropLbl.Add_DragLeave($handleDragLeave)
    $dropLbl.Add_DragDrop($handleDragDrop)
    $form.Add_DragEnter($handleDragEnter)
    $form.Add_DragDrop($handleDragDrop)

    $chkDontShow = New-Object System.Windows.Forms.CheckBox
    $chkDontShow.Text = '다음부터 이 안내 다시 보지 않기'
    $chkDontShow.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $chkDontShow.Location = New-Object System.Drawing.Point(28, 344)
    $chkDontShow.Size = New-Object System.Drawing.Size(240, 24)
    $form.Controls.Add($chkDontShow)

    $btnFeedback = New-Object System.Windows.Forms.Button
    $btnFeedback.Text = '피드백'
    $btnFeedback.FlatStyle = 'Flat'
    $btnFeedback.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnFeedback.Location = New-Object System.Drawing.Point(268, 338)
    $btnFeedback.Size = New-Object System.Drawing.Size(78, 34)
    $btnFeedback.Add_Click({
        $reporter = Join-Path $PSScriptRoot 'error_reporter.ps1'
        if (Test-Path -LiteralPath $reporter) {
            Start-Process -FilePath 'powershell.exe' -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$reporter`" -ShowFeedback"
        }
    })
    $form.Controls.Add($btnFeedback)

    $btnPrev = New-Object System.Windows.Forms.Button
    $btnPrev.Text = '이전'
    $btnPrev.FlatStyle = 'Flat'
    $btnPrev.Location = New-Object System.Drawing.Point(354, 338)
    $btnPrev.Size = New-Object System.Drawing.Size(82, 34)
    $form.Controls.Add($btnPrev)

    $btnNext = New-Object System.Windows.Forms.Button
    $btnNext.Text = '다음'
    $btnNext.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $btnNext.ForeColor = [System.Drawing.Color]::White
    $btnNext.FlatStyle = 'Flat'
    $btnNext.FlatAppearance.BorderSize = 0
    $btnNext.Location = New-Object System.Drawing.Point(444, 338)
    $btnNext.Size = New-Object System.Drawing.Size(94, 34)
    $form.Controls.Add($btnNext)

    function Update-StepUI {
        $s = $steps[$script:CurrentStep]
        $badgeLbl.Text = $s.badge
        $titleLbl.Text = $s.title
        $bodyLbl.Text = $s.body
        $dropPanel.Visible = ($script:CurrentStep -eq 0)
        $btnPrev.Enabled = ($script:CurrentStep -gt 0)
        if ($script:CurrentStep -eq ($steps.Count - 1)) {
            $btnNext.Text = '시작하기'
        } else {
            $btnNext.Text = '다음'
        }
    }

    $btnPrev.Add_Click({
        if ($script:CurrentStep -gt 0) {
            $script:CurrentStep--
            Update-StepUI
        }
    })

    $btnNext.Add_Click({
        if ($script:CurrentStep -lt ($steps.Count - 1)) {
            $script:CurrentStep++
            Update-StepUI
        } else {
            Save-OnboardingState -Completed $true -DontShowAgain $chkDontShow.Checked
            $form.Close()
        }
    })

    $form.Add_FormClosing({
        if ($chkDontShow.Checked) {
            Save-OnboardingState -Completed $true -DontShowAgain $true
        }
    })

    Update-StepUI
    [void]$form.ShowDialog()

    # If user dropped a PPT file during onboarding, return it so the launcher can open it directly
    return $script:DroppedFile
}

if ($MyInvocation.InvocationName -ne '.') {
    $state = Get-OnboardingState
    if ($ForceShow -or (-not $state.dontShowAgain -and -not $state.completed)) {
        $dropped = Show-OnboardingWizard -Launcher $LauncherPath
        if (-not [string]::IsNullOrWhiteSpace($dropped) -and -not [string]::IsNullOrWhiteSpace($LauncherPath) -and (Test-Path -LiteralPath $LauncherPath)) {
            Start-Process -FilePath 'powershell.exe' -ArgumentList "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$LauncherPath`" `"$dropped`""
        }
    }
}
