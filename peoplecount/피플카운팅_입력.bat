@echo off
chcp 65001 >nul
title 피플카운팅 입력
echo ================================================
echo   명동 피플카운팅 1F / 2F
echo   카메라 → 엑셀(heat·heatmap·weekly·PC1) 저장 → 구글 시트 PC01
echo ================================================
echo  어제까지 빠진 날짜를 모두 채웁니다. (월요일분이면 주 넘기기, 1일분이면 달 넘기기 포함)
echo.
set "LAST=기록 없음"
if exist "%~dp0last_run.txt" set /p LAST=<"%~dp0last_run.txt"
echo  ▶ 마지막 실행: %LAST%
echo.

echo  오래 쉬었다면 한 주씩 끊어서 채우고 캡쳐하세요. (예: 20261220 = 12/20 일요일까지만)
set "U="
set /p "U=어느 날짜까지 채울까요? (엔터=어제 / 예: 20261220): "
set "ARGS="
if not "%U%"=="" set ARGS=--until %U:~0,4%-%U:~4,2%-%U:~6,2%
echo.

set "PY=%LOCALAPPDATA%\Python\pythoncore-3.13-32\python.exe"
cd /d "%~dp0"
"%PY%" "%~dp0pc_daily.py" %ARGS%
set "RC=%errorlevel%"

for /f "delims=" %%i in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd HH:mm')"') do set "NOW=%%i"
set "RES=완료"
if not "%RC%"=="0" set "RES=실패 있음"
> "%~dp0last_run.txt" echo %NOW% / %RES%
echo.
if not "%RC%"=="0" (echo  [!] 실패한 항목이 있습니다. 위 내용을 확인하세요.) else (echo  완료되었습니다.)
echo  되돌리기: peoplecount\backup 폴더에 실행 전 엑셀 백업이 있습니다.
echo.
pause
