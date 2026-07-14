@echo off
REM 업종별 매출 스크리닝 + 전자상거래법 점검 도구 - Windows 실행 스크립트
REM 이 파일을 더블클릭하면 실행됩니다. (이 폴더를 통째로 복사해서 써도 동작함)

cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Python이 설치되어 있지 않습니다.
    echo https://www.python.org/downloads/ 에서 Python 3.9 이상을 설치한 뒤
    echo 설치 중 "Add python.exe to PATH"를 반드시 체크하세요.
    pause
    exit /b 1
)

python -c "import requests, bs4, flask, google.genai, openpyxl, docx, playwright" >nul 2>nul
if %errorlevel% neq 0 (
    echo 필요한 패키지를 설치합니다...
    python -m pip install requests beautifulsoup4 flask google-genai openpyxl python-docx playwright
)

if not exist "%LOCALAPPDATA%\ms-playwright" (
    echo 브라우저 엔진(Playwright Chromium)을 처음 한 번 내려받습니다... 몇 분 걸릴 수 있어요.
    python -m playwright install chromium
)

python webapp.py
if %errorlevel% neq 0 (
    echo.
    echo 앱 실행 중 오류가 발생했습니다. 위 메시지를 확인하세요.
    pause
)
