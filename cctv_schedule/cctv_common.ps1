# CCTV 뷰어 자동 켜기/끄기 - 공통 기능
# cctv_gui.ps1, cctv_action.ps1 에서 dot-source 로 불러 씁니다.

$Script:AppDir     = $PSScriptRoot
$Script:ConfigPath = Join-Path $AppDir 'config.json'
$Script:LogDir     = Join-Path $AppDir 'logs'
$Script:ActionPath = Join-Path $AppDir 'cctv_action.ps1'
$Script:TaskPath   = '\CCTV\'
$Script:TaskOn     = 'CCTV_Auto_On'
$Script:TaskOff    = 'CCTV_Auto_Off'
$Script:StartupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'CCTV_Auto_Check.lnk'
$Script:TitleMatch = '*SMART VIEWER*'
$Script:AllDays    = @('Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday')

function Get-CctvConfig {
    $cfg = [ordered]@{
        ExePath     = ''
        ProcessName = ''
        OnTime      = '08:50'
        OffTime     = '23:20'
        Days        = $Script:AllDays
        FullScreen  = $true
        PcSleep     = $true
        Notice      = $true
    }
    if (Test-Path $Script:ConfigPath) {
        $saved = Get-Content $Script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($k in @($cfg.Keys)) {
            if ($null -ne $saved.$k) { $cfg[$k] = $saved.$k }
        }
    }
    $cfg.Days = @($cfg.Days)
    return [pscustomobject]$cfg
}

function Save-CctvConfig($cfg) {
    $cfg | ConvertTo-Json | Set-Content -Path $Script:ConfigPath -Encoding UTF8
}

function Write-CctvLog([string]$msg) {
    if (-not (Test-Path $Script:LogDir)) { New-Item -ItemType Directory -Path $Script:LogDir | Out-Null }
    $file = Join-Path $Script:LogDir ((Get-Date).ToString('yyyy-MM') + '.log')
    $line = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss') + '  ' + $msg
    Add-Content -Path $file -Value $line -Encoding UTF8
}

# 실행 중인 SMART VIEWER 를 창 제목으로 찾기
function Find-Viewer {
    Get-Process | Where-Object { $_.MainWindowTitle -like $Script:TitleMatch } | Select-Object -First 1
}

function Get-ViewerProcesses($cfg) {
    if ($cfg.ProcessName) {
        return @(Get-Process -Name $cfg.ProcessName -ErrorAction SilentlyContinue)
    }
    return @(Get-Process | Where-Object { $_.MainWindowTitle -like $Script:TitleMatch })
}

function Start-Viewer($cfg) {
    $running = Get-ViewerProcesses $cfg
    if ($running.Count -gt 0) {
        Write-CctvLog '켜기: 이미 실행 중이라 건너뜀'
        return 'already'
    }
    if (-not $cfg.ExePath -or -not (Test-Path $cfg.ExePath)) {
        Write-CctvLog ('켜기 실패: 프로그램 경로가 없습니다 [' + $cfg.ExePath + ']')
        return 'nopath'
    }
    Start-Process -FilePath $cfg.ExePath -WorkingDirectory (Split-Path $cfg.ExePath)
    Write-CctvLog '켜기: 실행함'
    return 'started'
}

function Stop-Viewer($cfg, [int]$waitSec = 30) {
    $procs = Get-ViewerProcesses $cfg
    if ($procs.Count -eq 0) {
        Write-CctvLog '끄기: 이미 꺼져 있어 건너뜀'
        return 'already'
    }
    $ids = @($procs | ForEach-Object Id)
    foreach ($p in $procs) { try { [void]$p.CloseMainWindow() } catch {} }
    $deadline = (Get-Date).AddSeconds($waitSec)
    $pressed = $false
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 1
        if ((Get-ViewerProcesses $cfg).Count -eq 0) {
            if ($pressed) { Write-CctvLog '끄기: 확인창에서 [종료]를 눌러 정상 종료함' }
            else { Write-CctvLog '끄기: 정상 종료함' }
            return 'closed'
        }
        # "프로그램을 종료하시겠습니까?" 확인창이 뜨면 [종료] 누르기
        if (-not $pressed) { $pressed = Invoke-ExitConfirm $ids }
    }
    try {
        Get-ViewerProcesses $cfg | Stop-Process -Force -ErrorAction Stop
        Write-CctvLog ('끄기: ' + $waitSec + '초 안에 안 꺼져 강제 종료함')
        return 'killed'
    } catch {
        Write-CctvLog ('끄기 실패: ' + $_.Exception.Message)
        return 'failed'
    }
}

# ---- 전체 화면 (SMART VIEWER 단축키 Ctrl+Enter) ----
$Script:FullScreenKey = '^{ENTER}'

if (-not ('CctvWin' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class CctvWin {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint f, int x, int y, uint d, UIntPtr e);
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
}
'@
}
Add-Type -AssemblyName System.Windows.Forms

# 뷰어 프로세스의 창 중 이름이 '종료'인 버튼을 찾아 누름
function Invoke-ExitConfirm([int[]]$ids, [string]$buttonName = '종료') {
    try {
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $A = [System.Windows.Automation.AutomationElement]
        $root = $A::RootElement
        foreach ($id in $ids) {
            $pc = New-Object System.Windows.Automation.PropertyCondition($A::ProcessIdProperty, $id)
            $wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $pc)
            foreach ($w in $wins) {
                $nc = New-Object System.Windows.Automation.AndCondition(
                    (New-Object System.Windows.Automation.PropertyCondition($A::NameProperty, $buttonName)),
                    (New-Object System.Windows.Automation.OrCondition(
                        (New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)),
                        (New-Object System.Windows.Automation.PropertyCondition($A::ControlTypeProperty, [System.Windows.Automation.ControlType]::Pane)))))
                $btn = $w.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $nc)
                if (-not $btn) { continue }
                $ip = $null
                if ($btn.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$ip)) {
                    $ip.Invoke()
                } else {
                    # Invoke 를 지원하지 않는 버튼이면 버튼 가운데를 클릭
                    $r = $btn.Current.BoundingRectangle
                    [void][CctvWin]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle)
                    Start-Sleep -Milliseconds 300
                    [void][CctvWin]::SetCursorPos([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
                    [CctvWin]::mouse_event(0x2, 0, 0, 0, [UIntPtr]::Zero)
                    [CctvWin]::mouse_event(0x4, 0, 0, 0, [UIntPtr]::Zero)
                }
                return $true
            }
        }
    } catch {
        Write-CctvLog ('확인창 처리 오류: ' + $_.Exception.Message)
    }
    return $false
}

function Get-ViewerWindow($cfg) {
    Get-ViewerProcesses $cfg | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero } | Select-Object -First 1
}

# 창이 모니터 전체(작업 표시줄 포함)를 덮고 있으면 전체 화면으로 판단
function Test-ViewerFullScreen([IntPtr]$hwnd) {
    $r = New-Object CctvWin+RECT
    [void][CctvWin]::GetWindowRect($hwnd, [ref]$r)
    $scr = [System.Windows.Forms.Screen]::FromHandle($hwnd).Bounds
    return ($r.Left -le $scr.Left -and $r.Top -le $scr.Top -and $r.Right -ge $scr.Right -and $r.Bottom -ge $scr.Bottom)
}

# 뷰어 창이 뜰 때까지 기다린 뒤, 전체 화면이 아니면 Ctrl+Enter
function Set-ViewerFullScreen($cfg, [int]$waitSec = 120, [int]$settleSec = 20) {
    $deadline = (Get-Date).AddSeconds($waitSec)
    $p = $null
    while ((Get-Date) -lt $deadline) {
        $p = Get-ViewerWindow $cfg
        if ($p -and ($cfg.ProcessName -or $p.MainWindowTitle -like $Script:TitleMatch)) { break }
        $p = $null
        Start-Sleep -Seconds 2
    }
    if (-not $p) { Write-CctvLog '전체 화면: 뷰어 창을 찾지 못함'; return 'nowindow' }

    Start-Sleep -Seconds $settleSec   # 카메라 화면이 다 뜰 때까지 대기
    $p = Get-ViewerWindow $cfg
    if (-not $p) { Write-CctvLog '전체 화면: 뷰어 창이 사라짐'; return 'nowindow' }
    $h = $p.MainWindowHandle

    if (Test-ViewerFullScreen $h) { Write-CctvLog '전체 화면: 이미 전체 화면'; return 'already' }

    if ([CctvWin]::IsIconic($h)) { [void][CctvWin]::ShowWindow($h, 9) }   # 최소화돼 있으면 복원
    for ($i = 0; $i -lt 5; $i++) {
        [CctvWin]::keybd_event(0x12, 0, 0, [UIntPtr]::Zero)   # Alt 눌렀다 떼기 (포커스 가져오기 허용)
        [CctvWin]::keybd_event(0x12, 0, 2, [UIntPtr]::Zero)
        [void][CctvWin]::SetForegroundWindow($h)
        Start-Sleep -Milliseconds 500
        if ([CctvWin]::GetForegroundWindow() -eq $h) { break }
    }
    # 다른 창에 키가 가지 않도록, 뷰어가 맨 앞일 때만 보냄
    if ([CctvWin]::GetForegroundWindow() -ne $h) {
        Write-CctvLog '전체 화면 실패: 뷰어 창을 맨 앞으로 가져오지 못함'
        return 'failed'
    }
    [System.Windows.Forms.SendKeys]::SendWait($Script:FullScreenKey)
    Start-Sleep -Seconds 3
    if (Test-ViewerFullScreen $h) { Write-CctvLog '전체 화면: 전환함'; return 'done' }
    Write-CctvLog '전체 화면: Ctrl+Enter 보냄 (창 크기로는 확인 안 됨)'
    return 'sent'
}

# ---- PC 전원: 최대 절전으로 끄고, 예약 작업(WakeToRun)으로 깨우기 ----
function Get-CctvWakeTimers {
    $out = powercfg /query SCHEME_CURRENT SUB_SLEEP RTCWAKE 2>$null | Out-String
    $m = [regex]::Match($out, 'AC[^\r\n]*?(0x[0-9a-fA-F]+)')
    if ($m.Success) { return [Convert]::ToInt32($m.Groups[1].Value, 16) }
    return -1
}

# 전원 옵션의 '절전 모드 해제 타이머 허용'을 켬 (현재 전원 계획, 전원 연결 시)
function Enable-CctvWakeTimers {
    if ((Get-CctvWakeTimers) -eq 1) { return $true }
    powercfg /setacvalueindex SCHEME_CURRENT SUB_SLEEP RTCWAKE 1 2>$null | Out-Null
    powercfg /setactive SCHEME_CURRENT 2>$null | Out-Null
    $ok = ((Get-CctvWakeTimers) -eq 1)
    Write-CctvLog ('깨우기 타이머 허용: ' + $(if ($ok) { '켜짐' } else { '켜지 못함 (전원 옵션에서 직접 켜야 함)' }))
    return $ok
}

function Invoke-CctvPcSleep {
    Write-CctvLog 'PC 끄기: 최대 절전 시도'
    Start-Sleep -Seconds 5
    # 세 번째 인자 false = 깨우기 타이머 허용
    $ok = [System.Windows.Forms.Application]::SetSuspendState('Hibernate', $true, $false)
    if (-not $ok) {
        Write-CctvLog 'PC 끄기: 최대 절전이 꺼져 있어 절전으로 전환'
        $ok = [System.Windows.Forms.Application]::SetSuspendState('Suspend', $true, $false)
    }
    if (-not $ok) { Write-CctvLog 'PC 끄기 실패' }
    else { Write-CctvLog 'PC 켜짐 (깨어남)' }
}

# ---- 반투명 알림창 ----
# -Wait 이면 닫힐 때까지 기다리고, 취소하면 $true 반환
function Show-CctvNotice([string]$title, [string]$msg, [int]$sec, [string]$countText, [switch]$Cancelable, [switch]$Wait) {
    $arg = '-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + (Join-Path $Script:AppDir 'cctv_overlay.ps1') + '"' +
           ' -Title "' + $title + '" -Message "' + $msg + '" -Seconds ' + $sec + ' -CountText "' + $countText + '"'
    if ($Cancelable) { $arg += ' -Cancelable' }
    if ($Wait) {
        $p = Start-Process powershell.exe -ArgumentList $arg -WindowStyle Hidden -Wait -PassThru
        return ($p.ExitCode -eq 2)
    }
    Start-Process powershell.exe -ArgumentList $arg -WindowStyle Hidden | Out-Null
    return $false
}

function ConvertTo-Minutes([string]$hhmm) {
    $p = $hhmm.Split(':'); return [int]$p[0] * 60 + [int]$p[1]
}

# 지금이 켜져 있어야 하는 시간인지
function Test-InSchedule($cfg, [datetime]$now = (Get-Date)) {
    $on  = ConvertTo-Minutes $cfg.OnTime
    $off = ConvertTo-Minutes $cfg.OffTime
    $t   = $now.Hour * 60 + $now.Minute
    $today     = $now.DayOfWeek.ToString()
    $yesterday = $now.AddDays(-1).DayOfWeek.ToString()
    if ($on -eq $off) { return $false }
    if ($on -lt $off) {
        return ($cfg.Days -contains $today) -and $t -ge $on -and $t -lt $off
    }
    # 자정을 넘기는 경우 (예: 18:00 ~ 02:00)
    return (($cfg.Days -contains $today) -and $t -ge $on) -or (($cfg.Days -contains $yesterday) -and $t -lt $off)
}

function New-CctvAction([string]$mode) {
    $arg = '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $Script:ActionPath + '" -Mode ' + $mode
    New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arg -WorkingDirectory $Script:AppDir
}

function Register-CctvSchedule($cfg) {
    if ($cfg.Days.Count -eq 0) { throw '요일을 하나 이상 선택하세요.' }
    $user = "$env:USERDOMAIN\$env:USERNAME"
    $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
    # 놓친 예약은 나중에 실행하지 않음 (아침에 PC를 켜자마자 꺼지는 일 방지). 로그인 시 점검은 시작프로그램 바로가기가 맡음.
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5) -MultipleInstances IgnoreNew
    # 켜기 예약은 절전/최대 절전 중인 PC를 깨워서 실행
    $onSettings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5) -MultipleInstances IgnoreNew -WakeToRun

    $onDays = [System.DayOfWeek[]]$cfg.Days
    $offDays = $onDays
    if ((ConvertTo-Minutes $cfg.OffTime) -lt (ConvertTo-Minutes $cfg.OnTime)) {
        # 자정 넘겨 끄면 끄는 요일은 다음 날
        $offDays = [System.DayOfWeek[]]($onDays | ForEach-Object { [System.DayOfWeek](([int]$_ + 1) % 7) })
    }
    $onTrig  = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $onDays  -At ([datetime]::ParseExact($cfg.OnTime,  'HH:mm', $null))
    $offTrig = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $offDays -At ([datetime]::ParseExact($cfg.OffTime, 'HH:mm', $null))

    Register-ScheduledTask -TaskPath $Script:TaskPath -TaskName $Script:TaskOn  -Action (New-CctvAction 'On')  -Trigger $onTrig  -Principal $principal -Settings $onSettings -Description 'CCTV 뷰어 자동 켜기' -Force | Out-Null
    Register-ScheduledTask -TaskPath $Script:TaskPath -TaskName $Script:TaskOff -Action (New-CctvAction 'Off') -Trigger $offTrig -Principal $principal -Settings $settings -Description 'CCTV 뷰어 자동 끄기' -Force | Out-Null

    # 로그인(재부팅) 2분 뒤 시간표대로 맞추는 바로가기
    $ws = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut($Script:StartupLnk)
    $lnk.TargetPath = 'powershell.exe'
    $lnk.Arguments = '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $Script:ActionPath + '" -Mode Check -DelaySec 120'
    $lnk.WorkingDirectory = $Script:AppDir
    $lnk.WindowStyle = 7
    $lnk.Save()

    if ($cfg.PcSleep) { [void](Enable-CctvWakeTimers) }
    Write-CctvLog ('예약 저장: 켜기 ' + $cfg.OnTime + ', 끄기 ' + $cfg.OffTime + ', 요일 ' + ($cfg.Days -join ',') + ', PC 끄기 ' + [bool]$cfg.PcSleep)
}

function Unregister-CctvSchedule {
    foreach ($n in @($Script:TaskOn, $Script:TaskOff)) {
        Unregister-ScheduledTask -TaskPath $Script:TaskPath -TaskName $n -Confirm:$false -ErrorAction SilentlyContinue
    }
    if (Test-Path $Script:StartupLnk) { Remove-Item $Script:StartupLnk -Force }
    Write-CctvLog '예약 해제'
}

function Test-CctvScheduled {
    $t = Get-ScheduledTask -TaskPath $Script:TaskPath -TaskName $Script:TaskOn -ErrorAction SilentlyContinue
    return ($null -ne $t -and $t.State -ne 'Disabled')
}
