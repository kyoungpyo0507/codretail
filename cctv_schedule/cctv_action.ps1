# 예약 작업이 실행하는 스크립트
#   -Mode On    : 뷰어 켜기
#   -Mode Off   : 뷰어 끄기 (+ PC 최대 절전)
#   -Mode Check : 지금 시간표에 맞게 켜거나 끄기 (로그인 시)
param(
    [ValidateSet('On','Off','Check')][string]$Mode = 'Check',
    [int]$DelaySec = 0
)

. (Join-Path $PSScriptRoot 'cctv_common.ps1')

try {
    if ($DelaySec -gt 0) { Start-Sleep -Seconds $DelaySec }
    $cfg = Get-CctvConfig
    switch ($Mode) {
        'On'  {
            if ($cfg.PcSleep) { Start-Sleep -Seconds 30 }   # 깨어난 직후 네트워크 연결 대기
            if ($cfg.Notice) { [void](Show-CctvNotice 'CCTV 자동 켜기' 'CCTV 뷰어를 실행하고|전체 화면으로 전환합니다. 잠시 기다려 주세요.' 25 '{0}초 뒤 닫힙니다') }
            [void](Start-Viewer $cfg)
            if ($cfg.FullScreen) { [void](Set-ViewerFullScreen $cfg) }
        }
        'Off' {
            if ($cfg.Notice) {
                $what = 'CCTV 뷰어를 끕니다.'
                if ($cfg.PcSleep) { $what = 'CCTV 뷰어를 끄고 PC를 최대 절전으로 끕니다.|내일 ' + $cfg.OnTime + '에 자동으로 켜집니다.' }
                if (Show-CctvNotice 'CCTV 자동 끄기' $what 30 '{0}초 뒤 진행합니다' -Cancelable -Wait) {
                    Write-CctvLog '끄기: 알림창에서 취소함 (오늘은 건너뜀)'
                    return
                }
            }
            [void](Stop-Viewer $cfg)
            if ($cfg.PcSleep) { Invoke-CctvPcSleep }
        }
        'Check' {
            if (Test-InSchedule $cfg) {
                Write-CctvLog '로그인 점검: 운영 시간 → 켜짐 상태로'
                if ($cfg.Notice) { [void](Show-CctvNotice 'CCTV 자동 켜기' 'CCTV 뷰어를 확인하고|전체 화면으로 전환합니다.' 25 '{0}초 뒤 닫힙니다') }
                [void](Start-Viewer $cfg)
                if ($cfg.FullScreen) { [void](Set-ViewerFullScreen $cfg) }
            } else {
                Write-CctvLog '로그인 점검: 운영 시간 외 → 꺼짐 상태로'
                [void](Stop-Viewer $cfg)
            }
        }
    }
} catch {
    Write-CctvLog ('오류(' + $Mode + '): ' + $_.Exception.Message)
    exit 1
}
