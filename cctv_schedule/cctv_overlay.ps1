# 자동 켜기/끄기 때 화면 가운데에 띄우는 반투명 알림창
#   -Seconds    : 표시 시간(카운트다운)
#   -Cancelable : [취소] 버튼 표시. 취소하면 종료 코드 2
param(
    [string]$Title = 'CCTV 자동 켜기/끄기',
    [string]$Message = '',
    [int]$Seconds = 20,
    [string]$CountText = '{0}초 뒤 진행합니다',
    [switch]$Cancelable
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
if (-not ('CctvOverlayForm' -as [type])) {
    Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing @'
using System.Windows.Forms;
public class CctvOverlayForm : Form {
    // 뜰 때 다른 창(뷰어)의 포커스를 빼앗지 않음
    protected override bool ShowWithoutActivation { get { return true; } }
    protected override CreateParams CreateParams {
        get { CreateParams cp = base.CreateParams; cp.ExStyle |= 0x08000000 | 0x00000008 | 0x00000080; return cp; } // NOACTIVATE | TOPMOST | TOOLWINDOW
    }
}
'@
}

$white = [System.Drawing.Color]::White
$form = New-Object CctvOverlayForm
$form.FormBorderStyle = 'None'
$form.ShowInTaskbar = $false
$form.TopMost = $true
$form.BackColor = [System.Drawing.Color]::FromArgb(25, 25, 25)
$form.Opacity = 0.85
$form.StartPosition = 'Manual'
$h = 170; if ($Cancelable) { $h = 215 }
$form.Size = New-Object System.Drawing.Size(520, $h)
$wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$form.Location = New-Object System.Drawing.Point(($wa.Left + ($wa.Width - 520) / 2), ($wa.Top + ($wa.Height - $h) / 2))

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = $Title
$lblTitle.Font = New-Object System.Drawing.Font('맑은 고딕', 16, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = $white
$lblTitle.Location = New-Object System.Drawing.Point(24, 18)
$lblTitle.Size = New-Object System.Drawing.Size(472, 36)
$form.Controls.Add($lblTitle)

$lblMsg = New-Object System.Windows.Forms.Label
$lblMsg.Text = $Message.Replace('|', [Environment]::NewLine)   # | = 줄바꿈
$lblMsg.Font = New-Object System.Drawing.Font('맑은 고딕', 11)
$lblMsg.ForeColor = [System.Drawing.Color]::Gainsboro
$lblMsg.Location = New-Object System.Drawing.Point(24, 60)
$lblMsg.Size = New-Object System.Drawing.Size(472, 52)
$form.Controls.Add($lblMsg)

$lblCount = New-Object System.Windows.Forms.Label
$lblCount.Font = New-Object System.Drawing.Font('맑은 고딕', 11, [System.Drawing.FontStyle]::Bold)
$lblCount.ForeColor = [System.Drawing.Color]::FromArgb(255, 200, 80)
$lblCount.Location = New-Object System.Drawing.Point(24, 118)
$lblCount.Size = New-Object System.Drawing.Size(472, 26)
$form.Controls.Add($lblCount)

$script:cancelled = $false
if ($Cancelable) {
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = '취소 (오늘은 건너뛰기)'
    $btn.Font = New-Object System.Drawing.Font('맑은 고딕', 10, [System.Drawing.FontStyle]::Bold)
    $btn.FlatStyle = 'Flat'
    $btn.ForeColor = $white
    $btn.BackColor = [System.Drawing.Color]::FromArgb(180, 40, 40)
    $btn.Location = New-Object System.Drawing.Point(24, 155)
    $btn.Size = New-Object System.Drawing.Size(472, 40)
    $btn.Add_Click({ $script:cancelled = $true; $form.Close() })
    $form.Controls.Add($btn)
}

$script:left = $Seconds
$lblCount.Text = [string]::Format($CountText, $script:left)
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 1000
$timer.Add_Tick({
    $script:left--
    if ($script:left -le 0) { $form.Close(); return }
    $lblCount.Text = [string]::Format($CountText, $script:left)
})
$timer.Start()
[System.Windows.Forms.Application]::Run($form)
$timer.Stop()
if ($script:cancelled) { exit 2 }
exit 0
