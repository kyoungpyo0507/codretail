# CCTV 뷰어 자동 켜기/끄기 - 설정 화면
. (Join-Path $PSScriptRoot 'cctv_common.ps1')

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$cfg = Get-CctvConfig

# 경로가 비어 있으면 실행 중인 뷰어에서 자동으로 찾기
if (-not $cfg.ExePath) {
    $v = Find-Viewer
    if ($v -and $v.Path) {
        $cfg.ExePath = $v.Path
        $cfg.ProcessName = $v.ProcessName
    }
}

$font     = New-Object System.Drawing.Font('맑은 고딕', 10)
$fontBold = New-Object System.Drawing.Font('맑은 고딕', 10, [System.Drawing.FontStyle]::Bold)

$form = New-Object System.Windows.Forms.Form
$form.Text = 'CCTV 자동 켜기/끄기'
$form.ClientSize = New-Object System.Drawing.Size(460, 537)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedSingle'
$form.MaximizeBox = $false
$form.Font = $font

function Add-Label($text, $x, $y, $w = 90, $bold = $false) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, 24)
    if ($bold) { $l.Font = $fontBold }
    $form.Controls.Add($l); return $l
}
function Add-Button($text, $x, $y, $w = 100) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text; $b.Location = New-Object System.Drawing.Point($x, $y)
    $b.Size = New-Object System.Drawing.Size($w, 34)
    $form.Controls.Add($b); return $b
}
function New-TimePicker($value, $x, $y) {
    $p = New-Object System.Windows.Forms.DateTimePicker
    $p.Format = 'Custom'; $p.CustomFormat = 'HH:mm'; $p.ShowUpDown = $true
    $p.Value = [datetime]::ParseExact($value, 'HH:mm', $null)
    $p.Location = New-Object System.Drawing.Point($x, $y)
    $p.Size = New-Object System.Drawing.Size(90, 26)
    $form.Controls.Add($p); return $p
}

# 프로그램 경로
[void](Add-Label '프로그램' 20 22)
$txtPath = New-Object System.Windows.Forms.TextBox
$txtPath.Location = New-Object System.Drawing.Point(110, 20)
$txtPath.Size = New-Object System.Drawing.Size(250, 26)
$txtPath.ReadOnly = $true
$txtPath.Text = $cfg.ExePath
$form.Controls.Add($txtPath)
$btnFind = Add-Button '찾기' 370 17 70

# 시간
[void](Add-Label '켜는 시간' 20 67)
$pickOn = New-TimePicker $cfg.OnTime 110 64
[void](Add-Label '끄는 시간' 230 67)
$pickOff = New-TimePicker $cfg.OffTime 320 64

# 요일
[void](Add-Label '요일' 20 112)
$dayNames = @('월','화','수','목','금','토','일')
$dayBoxes = @()
for ($i = 0; $i -lt 7; $i++) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $dayNames[$i]
    $c.Location = New-Object System.Drawing.Point((110 + $i * 47), 110)
    $c.Size = New-Object System.Drawing.Size(46, 24)
    $c.Checked = ($cfg.Days -contains $Script:AllDays[$i])
    $form.Controls.Add($c); $dayBoxes += $c
}

# 전체 화면
$chkFull = New-Object System.Windows.Forms.CheckBox
$chkFull.Text = '켜진 뒤 전체 화면으로 전환 (Ctrl+Enter)'
$chkFull.Location = New-Object System.Drawing.Point(110, 145)
$chkFull.Size = New-Object System.Drawing.Size(330, 24)
$chkFull.Checked = [bool]$cfg.FullScreen
$form.Controls.Add($chkFull)
$chkSleep = New-Object System.Windows.Forms.CheckBox
$chkSleep.Text = '끄는 시간에 PC도 끄기 (최대 절전 → 켜는 시간에 자동 켜짐)'
$chkSleep.Location = New-Object System.Drawing.Point(110, 172)
$chkSleep.Size = New-Object System.Drawing.Size(345, 24)
$chkSleep.Checked = [bool]$cfg.PcSleep
$form.Controls.Add($chkSleep)
$chkNotice = New-Object System.Windows.Forms.CheckBox
$chkNotice.Text = '자동으로 켜고 끌 때 알림창 띄우기 (끌 때는 취소 가능)'
$chkNotice.Location = New-Object System.Drawing.Point(110, 199)
$chkNotice.Size = New-Object System.Drawing.Size(345, 24)
$chkNotice.Checked = [bool]$cfg.Notice
$form.Controls.Add($chkNotice)

# 상태
$grp = New-Object System.Windows.Forms.GroupBox
$grp.Text = '상태'
$grp.Location = New-Object System.Drawing.Point(20, 237)
$grp.Size = New-Object System.Drawing.Size(420, 80)
$form.Controls.Add($grp)
$lblSched = New-Object System.Windows.Forms.Label
$lblSched.Location = New-Object System.Drawing.Point(15, 25); $lblSched.Size = New-Object System.Drawing.Size(390, 22)
$lblSched.Font = $fontBold
$grp.Controls.Add($lblSched)
$lblRun = New-Object System.Windows.Forms.Label
$lblRun.Location = New-Object System.Drawing.Point(15, 50); $lblRun.Size = New-Object System.Drawing.Size(390, 22)
$grp.Controls.Add($lblRun)

# 버튼
$btnSave  = Add-Button '저장 (예약 켜기)' 20 337 200
$btnUnreg = Add-Button '예약 해제' 240 337 200
$btnOn    = Add-Button '지금 켜기' 20 382 200
$btnOff   = Add-Button '지금 끄기' 240 382 200
$btnLog   = Add-Button '기록 보기' 20 427 200
$btnClose = Add-Button '닫기' 240 427 200
$btnPreview = Add-Button '알림창 미리보기 (실제로 끄지 않음)' 20 472 420
$btnSave.Font = $fontBold

function Read-Form {
    $cfg.ExePath = $txtPath.Text
    $cfg.OnTime  = $pickOn.Value.ToString('HH:mm')
    $cfg.OffTime = $pickOff.Value.ToString('HH:mm')
    $days = @()
    for ($i = 0; $i -lt 7; $i++) { if ($dayBoxes[$i].Checked) { $days += $Script:AllDays[$i] } }
    $cfg.Days = $days
    $cfg.FullScreen = $chkFull.Checked
    $cfg.PcSleep = $chkSleep.Checked
    $cfg.Notice = $chkNotice.Checked
}

function Update-Status {
    if (Test-CctvScheduled) {
        $lblSched.Text = '● 예약 켜짐'
        $lblSched.ForeColor = [System.Drawing.Color]::ForestGreen
    } else {
        $lblSched.Text = '○ 예약 꺼짐 (저장을 눌러야 자동으로 동작합니다)'
        $lblSched.ForeColor = [System.Drawing.Color]::Firebrick
    }
    if ((Get-ViewerProcesses $cfg).Count -gt 0) { $lblRun.Text = 'CCTV 뷰어: 지금 실행 중' }
    else { $lblRun.Text = 'CCTV 뷰어: 지금 꺼져 있음' }
}

function Show-Msg($text, $icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($form, $text, 'CCTV 자동 켜기/끄기', 'OK', $icon)
}

$btnFind.Add_Click({
    $v = Find-Viewer
    if ($v -and $v.Path) {
        $txtPath.Text = $v.Path
        $cfg.ProcessName = $v.ProcessName
        Show-Msg ("실행 중인 CCTV 뷰어를 찾았습니다.`n`n" + $v.Path)
        return
    }
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'CCTV 뷰어 실행 파일(.exe)을 고르세요'
    $dlg.Filter = '실행 파일 (*.exe)|*.exe'
    if ($dlg.ShowDialog($form) -eq 'OK') {
        $txtPath.Text = $dlg.FileName
        $cfg.ProcessName = [System.IO.Path]::GetFileNameWithoutExtension($dlg.FileName)
    }
})

$btnSave.Add_Click({
    Read-Form
    if (-not $cfg.ExePath) { Show-Msg '먼저 [찾기]로 CCTV 뷰어 프로그램을 지정하세요.' 'Warning'; return }
    if ($cfg.OnTime -eq $cfg.OffTime) { Show-Msg '켜는 시간과 끄는 시간이 같습니다.' 'Warning'; return }
    try {
        if (-not $cfg.ProcessName) { $cfg.ProcessName = [System.IO.Path]::GetFileNameWithoutExtension($cfg.ExePath) }
        Save-CctvConfig $cfg
        Register-CctvSchedule $cfg
        Update-Status
        $msg = "저장했습니다.`n`n매주 " + (($dayBoxes | Where-Object Checked | ForEach-Object Text) -join ',') + "`n" + $cfg.OnTime + ' 켜기 / ' + $cfg.OffTime + ' 끄기'
        if ($cfg.PcSleep) {
            $msg += "`n`n" + $cfg.OffTime + '에 PC를 최대 절전으로 끄고, ' + $cfg.OnTime + '에 자동으로 켭니다.'
            if ((Get-CctvWakeTimers) -ne 1) { $msg += "`n`n※ 자동 켜기 허용을 켜지 못했습니다. 기록 보기를 확인하세요." }
        }
        Show-Msg $msg
    } catch {
        Show-Msg ('저장 실패: ' + $_.Exception.Message) 'Error'
    }
})

$btnUnreg.Add_Click({
    Unregister-CctvSchedule
    Update-Status
    Show-Msg '예약을 해제했습니다. 이제 자동으로 켜고 끄지 않습니다.'
})

$btnOn.Add_Click({
    Read-Form
    $r = Start-Viewer $cfg
    if ($r -eq 'nopath') { Show-Msg '프로그램 경로가 없습니다. [찾기]를 눌러 주세요.' 'Warning'; return }
    if ($cfg.FullScreen) {
        $form.Cursor = 'WaitCursor'
        $settle = 3; if ($r -eq 'started') { $settle = 20 }
        $f = Set-ViewerFullScreen $cfg 60 $settle
        $form.Cursor = 'Default'
        if ($f -eq 'failed' -or $f -eq 'nowindow') { Show-Msg '전체 화면 전환을 못 했습니다. 기록 보기에서 이유를 확인하세요.' 'Warning' }
    } else { Start-Sleep -Seconds 2 }
    Update-Status
})

$btnOff.Add_Click({
    Read-Form
    $form.Cursor = 'WaitCursor'
    $r = Stop-Viewer $cfg
    $form.Cursor = 'Default'
    if ($r -eq 'failed') { Show-Msg '끄지 못했습니다. 기록 보기에서 이유를 확인하세요.' 'Warning' }
    Update-Status
})

$btnLog.Add_Click({
    $file = Join-Path $Script:LogDir ((Get-Date).ToString('yyyy-MM') + '.log')
    if (Test-Path $file) { Start-Process notepad.exe -ArgumentList ('"' + $file + '"') }
    else { Show-Msg '아직 기록이 없습니다.' }
})

$btnClose.Add_Click({ $form.Close() })

$btnPreview.Add_Click({
    Read-Form
    $what = 'CCTV 뷰어를 끕니다.'
    if ($cfg.PcSleep) { $what = 'CCTV 뷰어를 끄고 PC를 최대 절전으로 끕니다.|내일 ' + $cfg.OnTime + '에 자동으로 켜집니다.' }
    $cancel = Show-CctvNotice '[미리보기] CCTV 자동 끄기' $what 10 '{0}초 뒤 닫힙니다 (미리보기라 실제로 끄지 않습니다)' -Cancelable -Wait
    if ($cancel) { Show-Msg '[취소]가 잘 눌렸습니다. 실제 예약에서는 그날 끄기를 건너뜁니다.' }
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 5000
$timer.Add_Tick({ Update-Status })
$timer.Start()

Update-Status
[void]$form.ShowDialog()
$timer.Stop()
