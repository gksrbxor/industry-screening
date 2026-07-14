#!/bin/bash
# 업종별 매출 스크리닝 + 전자상거래법 점검 도구 - Mac 실행 스크립트
# Finder에서 이 파일을 더블클릭하면 실행됩니다.

cd "$(dirname "$0")"

if ! command -v python3 >/dev/null 2>&1; then
    echo "Python3이 설치되어 있지 않습니다. https://www.python.org/downloads/ 에서 설치하세요."
    read -p "엔터를 누르면 창이 닫힙니다..."
    exit 1
fi

if ! python3 -c "import requests, bs4, flask, google.genai, openpyxl, docx, playwright" >/dev/null 2>&1; then
    echo "필요한 패키지를 설치합니다..."
    python3 -m pip install requests beautifulsoup4 flask google-genai openpyxl python-docx playwright
fi

if [ ! -d "$HOME/Library/Caches/ms-playwright" ] && [ ! -d "$HOME/.cache/ms-playwright" ]; then
    echo "브라우저 엔진(Playwright Chromium)을 처음 한 번 내려받습니다... (몇 분 걸릴 수 있어요)"
    python3 -m playwright install chromium
fi

python3 webapp.py
STATUS=$?

if [ $STATUS -ne 0 ]; then
    echo ""
    echo "앱 실행 중 오류가 발생했습니다. 위 메시지를 확인하세요."
    read -p "엔터를 누르면 창이 닫힙니다..."
fi
