@echo off
chcp 65001 >nul
title 오클리 상품별 매출흐름 다운로드
echo ================================================
echo   오클리 상품별 매출흐름 - 7개 매장
echo   다운로드 → 새로고침 → 이어 붙이기 → raw 이동 → 슬랙 → 구글 시트
echo ================================================
echo  준비: Midas7Head 로그인 (상품별 매출흐름 화면은 자동으로 열림)
echo  실행 중에는 마우스/키보드를 만지지 마세요.
echo.
set "LAST=기록 없음"
if exist "%~dp0last_run.txt" set /p LAST=<"%~dp0last_run.txt"
echo  ▶ 마지막 실행: %LAST%
echo.
set "D="
set /p "D=날짜 입력 (엔터=어제 / 예: 20261208 / 기간: 20261201-20261207): "
set "S="
echo  매장 번호: 1.잠실 2.부산 3.영등포 4.홍대 5.수원 6.제주 7.용산
set /p "S=매장 (엔터=전체 / 예: 1,2): "
set "O="
set /p "O=이미 있는 파일 덮어쓰기? (y / 엔터=건너뛰기): "
set "R="
set /p "R=매장별 2026.xlsx 새로고침? (엔터=예 / n=아니오): "
set "A="
set /p "A=2026값·전매장 보고용에 이어 붙이기? (엔터=예 / n=아니오): "
set "K="
set /p "K=슬랙 '나와의 대화'로 매출 보고 보내기? (엔터=예 / n=아니오): "

set "PY=%LOCALAPPDATA%\Python\pythoncore-3.13-32\python.exe"
set "ARGS="
set "SARGS="
if not "%D%"=="" set ARGS=%ARGS% --date "%D%"
if not "%S%"=="" set ARGS=%ARGS% --stores "%S%"
if not "%S%"=="" set SARGS=--stores "%S%"
if /i "%O%"=="y" set ARGS=%ARGS% --overwrite
cd /d "%~dp0"

set "FAIL=0"
set "KFAIL=0"
echo.
echo [1/6] Midas 다운로드
"%PY%" "%~dp0oakley_sales_flow.py" %ARGS%
if errorlevel 1 set "FAIL=1"

if /i "%R%"=="n" goto append
echo.
echo [2/6] 엑셀 새로고침
"%PY%" "%~dp0refresh_workbooks.py" %SARGS%
if errorlevel 1 set "FAIL=1"

:append
if /i "%A%"=="n" goto slack
echo.
echo [3/6] 2026값 · 전매장 보고용 이어 붙이기 (실행 전 자동 백업)
"%PY%" "%~dp0append_values.py" %SARGS%
if errorlevel 1 set "FAIL=1"

rem 새로고침·이어 붙이기를 모두 했고 실패가 없을 때만 2026 폴더 파일을 raw 로 옮김
if /i "%R%"=="n" goto slack
if "%FAIL%"=="1" (echo. & echo [4/6] 앞 단계 실패로 raw 이동은 하지 않음 & goto slack)
echo.
echo [4/6] 2026 폴더 파일을 raw 폴더로 이동
"%PY%" "%~dp0move_to_raw.py" %SARGS%
if errorlevel 1 set "FAIL=1"

:slack
if /i "%K%"=="n" goto gsheet
if "%FAIL%"=="1" (echo. & echo [5/6] 앞 단계 실패로 슬랙 보고는 보내지 않음 & goto gsheet)
echo.
echo [5/6] 슬랙 매출 보고
set "KARGS="
if not "%D%"=="" set KARGS=--date "%D%"
"%PY%" "%~dp0slack_report.py" %KARGS% --send
rem 슬랙 실패는 데이터와 무관하므로 구글 시트 단계는 막지 않음
if errorlevel 1 set "KFAIL=1"

:gsheet
rem 구글 시트는 마지막 날짜 다음 날부터 붙이므로, 일부 매장만 붙은 날짜가 넘어가지 않게 실패가 없을 때만
if /i "%A%"=="n" goto done
if "%FAIL%"=="1" (echo. & echo [6/6] 앞 단계 실패로 구글 시트는 붙이지 않음 & goto done)
echo.
echo [6/6] 구글 시트 이어 붙이기 (루커 스튜디오용)
"%PY%" "%~dp0gsheet_append.py" --send
if errorlevel 1 set "FAIL=1"

:done
if "%KFAIL%"=="1" set "FAIL=1"
rem 마지막 실행 기록 저장 (다음 실행 때 맨 위에 표시)
set "DD=%D%"
if "%DD%"=="" for /f %%i in ('powershell -NoProfile -Command "(Get-Date).AddDays(-1).ToString('yyyyMMdd')"') do set "DD=%%i"
for /f "delims=" %%i in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd HH:mm')"') do set "NOW=%%i"
set "RES=완료"
if "%FAIL%"=="1" set "RES=실패 있음"
set "SS=전체 매장"
if not "%S%"=="" set "SS=매장 %S%"
> "%~dp0last_run.txt" echo %NOW% / 데이터 %DD% / %SS% / %RES%
echo.
if "%FAIL%"=="1" (echo  [!] 실패한 항목이 있습니다. 위 내용을 확인하세요.) else (echo  완료되었습니다.)
echo  되돌리기: midas_auto 폴더의 restore_backup.py
echo.
pause
