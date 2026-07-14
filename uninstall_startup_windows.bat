@echo off
REM install_startup_windows.bat 으로 등록한 자동 실행을 취소합니다.

schtasks /Delete /TN "IndustryScreeningWebApp" /F

echo.
echo 자동 실행 등록이 해제되었습니다.
pause
