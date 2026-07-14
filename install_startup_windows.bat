@echo off
REM 윈도우 로그인 시 이 웹앱이 자동으로 백그라운드에서 실행되도록 등록합니다.
REM (맥의 launchd 상시실행과 같은 역할 — 등록 후엔 브라우저에서 http://localhost:5057 로 바로 접속 가능)

set SCRIPT_DIR=%~dp0
set TASK_NAME=IndustryScreeningWebApp

schtasks /Create /TN "%TASK_NAME%" /TR "cmd /c cd /d \"%SCRIPT_DIR%\" && set NO_AUTO_OPEN=1 && python webapp.py" /SC ONLOGON /RL LIMITED /F

if %errorlevel% neq 0 (
    echo.
    echo 등록에 실패했습니다. 이 파일을 "관리자 권한으로 실행"으로 다시 시도해보세요.
    pause
    exit /b 1
)

echo.
echo 등록 완료! 다음 윈도우 로그인부터 자동으로 실행되고, http://localhost:5057 로 접속하면 됩니다.
echo 지금 바로 실행해보려면 아래 명령을 입력하세요:
echo     schtasks /Run /TN "%TASK_NAME%"
echo.
echo 자동 실행을 취소하려면 uninstall_startup_windows.bat 을 실행하세요.
pause
