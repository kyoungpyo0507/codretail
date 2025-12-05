# 엑셀 선택 범위 캡쳐
# 엑셀에서 범위를 선택하고 Ctrl+Shift+S → 다운로드\엑셀캡쳐\ 에 PNG 저장 + 클립보드에 이미지 복사
# 엑셀이 맨 앞에 있을 때만 동작하고, 다른 프로그램의 Ctrl+Shift+S는 그대로 둡니다.
param([switch]$Test)

Add-Type -AssemblyName System.Windows.Forms, System.Drawing

# 다운로드\엑셀캡쳐 (원드라이브 동기화 대상 아님)
$SaveDir = Join-Path (New-Object -ComObject Shell.Application).NameSpace('shell:Downloads').Self.Path '엑셀캡쳐'

function Save-ExcelSelection {
    $xl = $null
    try {
        $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
    } catch {
        return @{ ok = $false; msg = '실행 중인 엑셀을 찾지 못했습니다.' }
    }
    try {
        $sel = $xl.Selection
        if ($null -eq $sel) { throw 'no selection' }
        [void]$sel.CopyPicture(1, 2)   # xlScreen, xlBitmap : 화면에 보이는 모양 그대로
    } catch {
        return @{ ok = $false; msg = '셀 편집 중이거나 선택된 범위가 없습니다. Esc를 누른 뒤 다시 시도하세요.' }
    } finally {
        if ($xl) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    }

    $img = $null
    for ($i = 0; $i -lt 20 -and -not $img; $i++) {
        Start-Sleep -Milliseconds 100
        try { if ([Windows.Forms.Clipboard]::ContainsImage()) { $img = [Windows.Forms.Clipboard]::GetImage() } } catch {}
    }
    if (-not $img) { return @{ ok = $false; msg = '이미지를 만들지 못했습니다. 범위가 너무 크면 나눠서 저장해 보세요.' } }

    if (-not (Test-Path $SaveDir)) { [void](New-Item -ItemType Directory -Path $SaveDir) }
    $name = Get-Date -Format 'yyyy-MM-dd_HHmmss'
    $path = Join-Path $SaveDir "$name.png"
    $n = 2
    while (Test-Path $path) { $path = Join-Path $SaveDir "${name}_$n.png"; $n++ }
    $img.Save($path, [Drawing.Imaging.ImageFormat]::Png)
    $size = "$($img.Width)x$($img.Height)"
    $img.Dispose()
    return @{ ok = $true; path = $path; size = $size }
}

if ($Test) {
    $r = Save-ExcelSelection
    if ($r.ok) { "OK $($r.path) $($r.size)" } else { "FAIL $($r.msg)" }
    return
}

# ---- 한 번만 실행되게 ----
$created = $false
$mutex = New-Object Threading.Mutex($true, 'Local\ExcelCaptureTray', [ref]$created)
if (-not $created) {
    [Windows.Forms.MessageBox]::Show('엑셀 캡쳐가 이미 실행 중입니다. (작업표시줄 오른쪽 아래 아이콘)', '엑셀 캡쳐') | Out-Null
    return
}

# ---- 키보드 감지 (엑셀이 앞에 있을 때 Ctrl+Shift+S만 가로챔) ----
Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
public static class XlHook {
    delegate IntPtr Proc(int n, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int id, Proc cb, IntPtr hMod, uint tid);
    [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h);
    [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int n, IntPtr w, IntPtr l);
    [DllImport("kernel32.dll")] static extern IntPtr GetModuleHandle(string name);
    [DllImport("user32.dll")] static extern short GetAsyncKeyState(int vk);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    static Proc proc = Hook;
    static IntPtr hook = IntPtr.Zero;
    public static volatile bool Pending = false;
    public static void Start() { if (hook == IntPtr.Zero) hook = SetWindowsHookEx(13, proc, GetModuleHandle(null), 0); }
    public static void Stop() { if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; } }
    static bool Down(int vk) { return (GetAsyncKeyState(vk) & 0x8000) != 0; }
    static bool ExcelInFront() {
        uint pid; GetWindowThreadProcessId(GetForegroundWindow(), out pid);
        try { return Process.GetProcessById((int)pid).ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase); }
        catch { return false; }
    }
    static IntPtr Hook(int n, IntPtr w, IntPtr l) {
        if (n >= 0 && (w == (IntPtr)0x100 || w == (IntPtr)0x104)) {
            int vk = Marshal.ReadInt32(l);
            if (vk == 0x53 && Down(0x11) && Down(0x10) && !Down(0x12) && ExcelInFront()) {
                Pending = true;
                return (IntPtr)1;
            }
        }
        return CallNextHookEx(hook, n, w, l);
    }
}
'@

# ---- 트레이 아이콘 ----
$bmp = New-Object Drawing.Bitmap 16, 16
$g = [Drawing.Graphics]::FromImage($bmp)
$g.Clear([Drawing.Color]::FromArgb(33, 115, 70))
$g.FillRectangle([Drawing.Brushes]::White, 3, 4, 10, 8)
$g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(33, 115, 70))), 5, 6, 6, 4)
$g.Dispose()

$tray = New-Object Windows.Forms.NotifyIcon
$icoPath = Join-Path $PSScriptRoot 'icon.ico'
if (Test-Path $icoPath) { $tray.Icon = New-Object Drawing.Icon($icoPath, 16, 16) }
else { $tray.Icon = [Drawing.Icon]::FromHandle($bmp.GetHicon()) }
$tray.Text = '엑셀 캡쳐 (Ctrl+Shift+S)'
$tray.Visible = $true
$script:lastFile = $null

function Open-Folder {
    if ($script:lastFile -and (Test-Path $script:lastFile)) {
        Start-Process explorer.exe "/select,`"$($script:lastFile)`""
    } else {
        if (-not (Test-Path $SaveDir)) { [void](New-Item -ItemType Directory -Path $SaveDir) }
        Start-Process explorer.exe "`"$SaveDir`""
    }
}

$startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) '엑셀캡쳐.lnk'
function Set-AutoStart([bool]$on) {
    if ($on) {
        $sh = New-Object -ComObject WScript.Shell
        $lnk = $sh.CreateShortcut($startupLnk)
        $lnk.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $lnk.Arguments = "-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$PSCommandPath`""
        $lnk.WindowStyle = 7
        if (Test-Path $icoPath) { $lnk.IconLocation = "$icoPath,0" }
        $lnk.Save()
    } elseif (Test-Path $startupLnk) {
        Remove-Item $startupLnk
    }
}

$menu = New-Object Windows.Forms.ContextMenuStrip
$miFolder = $menu.Items.Add('저장 폴더 열기')
$miFolder.add_Click({ Open-Folder })
$miAuto = New-Object Windows.Forms.ToolStripMenuItem '윈도우 시작 시 자동 실행'
$miAuto.Checked = Test-Path $startupLnk
$miAuto.add_Click({ $miAuto.Checked = -not $miAuto.Checked; Set-AutoStart $miAuto.Checked })
[void]$menu.Items.Add($miAuto)
[void]$menu.Items.Add('-')
$miExit = $menu.Items.Add('종료')
$miExit.add_Click({
    $timer.Stop(); [XlHook]::Stop()
    $tray.Visible = $false; $tray.Dispose()
    [Windows.Forms.Application]::Exit()
})
$tray.ContextMenuStrip = $menu
$tray.add_DoubleClick({ Open-Folder })
$tray.add_BalloonTipClicked({ Open-Folder })

# ---- 단축키 처리 ----
$timer = New-Object Windows.Forms.Timer
$timer.Interval = 100
$timer.add_Tick({
    if ([XlHook]::Pending) {
        [XlHook]::Pending = $false
        $r = Save-ExcelSelection
        if ($r.ok) {
            $script:lastFile = $r.path
            $tray.ShowBalloonTip(2000, '저장됨', "$(Split-Path $r.path -Leaf)  ($($r.size))`n카톡에 바로 붙여넣기도 됩니다. 누르면 폴더 열기", 'Info')
        } else {
            $tray.ShowBalloonTip(3000, '저장 실패', $r.msg, 'Warning')
        }
    }
})

[XlHook]::Start()
$timer.Start()
$tray.ShowBalloonTip(2500, '엑셀 캡쳐 실행됨', '엑셀에서 범위 선택 후 Ctrl+Shift+S', 'Info')
[Windows.Forms.Application]::Run()
$mutex.ReleaseMutex()
