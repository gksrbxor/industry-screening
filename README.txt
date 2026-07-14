업종별 매출 스크리닝 + 전자상거래법 점검 도구 (웹앱)
=================================================

이 폴더 전체를 그대로 복사해서 다른 컴퓨터(Windows/Mac 모두)에서 실행할 수 있습니다.
회원가입 없이, 각자 자신의 DART Open API 키가 곧 접속 ID입니다. 브라우저에서
로컬 서버(http://127.0.0.1:5057)에 접속하는 방식이라 Mac/Windows 어디서든
브라우저만 있으면 동작합니다.

[처음 실행하는 사람 준비물]
1. DART API 키 발급 (무료, 즉시) — 필수
   https://opendart.fss.or.kr 접속 -> 회원가입 -> 오픈API 이용현황 -> 인증키 신청/관리

2. Gemini(Google AI) API 키 발급 (무료, 선택) — ③ 전자상거래법 점검 탭의
   "AI 자동판정"을 쓰려면 필요. 안 쓰면 생략 가능(사람이 직접 판정하는 방식만 사용).
   https://aistudio.google.com/apikey 접속 -> 구글 계정으로 로그인 -> 키 발급
   (gemini-2.5-flash는 무료 티어 대상이라 사용량이 아주 많지 않으면 비용이 안 듦)

3. Python 3.9 이상 설치되어 있을 것
   (Windows: https://www.python.org/downloads/ 에서 설치 시 "Add python.exe to PATH" 체크)

4. 필요한 패키지 설치 (최초 1회만, 실행 스크립트가 자동으로 설치도 해줌):
       pip install requests beautifulsoup4 flask google-genai openpyxl python-docx playwright
       playwright install chromium
   (playwright install chromium은 headless 브라우저 바이너리를 받는 과정이라 몇 분 걸릴 수 있고,
    자바스크립트로 렌더링되는 페이지의 판매자정보 팝업 등을 열어서 읽는 데 씀)

[실행 방법]
- Windows : 이 폴더의 run_app.bat 더블클릭
- Mac     : 이 폴더의 run_app.command 더블클릭 (또는 터미널에서 python3 webapp.py)

실행하면 자동으로 브라우저가 열립니다. 안 열리면 http://127.0.0.1:5057 로 직접 접속하세요.

[컴퓨터를 켤 때마다 자동으로 상시 실행되게 하기 — 선택사항]
매번 더블클릭하지 않고 로그인하면 자동으로 서버가 켜져 있게 하려면:
- Windows : install_startup_windows.bat 더블클릭 (해제하려면 uninstall_startup_windows.bat)
- Mac     : 터미널에서 아래 실행
    launchctl bootstrap gui/$(id -u) ~/Library/LaunchAgents/com.industryscreening.webapp.plist
  (plist가 없다면 먼저 이 폴더의 webapp.py 경로를 반영해 만들어야 함 — 처음 설정은 개발자에게 문의)

앱을 열면 로그인 화면이 뜹니다. 발급받은 DART API 키(필수)와 Gemini API 키(선택)를
입력하고 "접속"을 누르세요. "이 컴퓨터에 키 저장"을 체크하면 다음부터는 자동으로
입력되어 있습니다. (키는 이 컴퓨터의 사용자 홈 폴더 안에만 저장되고, 외부로 전송되지 않습니다.)

[구성]
- webapp.py                   : 웹앱 본체 (실행할 파일)
- templates/, static/         : 화면 HTML/CSS
- screening.db                 : 데이터가 쌓이는 SQLite DB (앱과 같은 폴더에 있어야 함)
- init_db.py                   : DB 스키마 정의 (webapp.py가 최초 실행 시 자동으로 호출함)
- run_pipeline.py 등 나머지    : 앱 내부에서 자동으로 호출하는 파이프라인 스크립트들
  (fetch_corp_code.py, fetch_company_overview.py, filter_by_industry.py,
   fetch_financials.py, discover_industry_code.py, export_ranking.py)

[화면 구성]
① 업종 스크리닝 탭
   - 업종명 + 업종코드 입력 (모르면 "대표기업으로 탐색" 버튼으로 실제 후보 기업
     이름 몇 개를 넣어 업종코드를 자동으로 찾을 수 있음)
   - "파이프라인 실행" -> 매출 순위 표가 뜨고, "CSV로 내보내기"로 저장 가능
   - 검색 결과가 0건이면(유사어 문제 등) "비슷한 업종 찾기"에 대표 기업 이름을
     넣으면 실제 업종코드로 기존 데이터를 다시 찾아줌

② 판매채널 관리 탭
   - ①에서 찾은 회사 중 실제로 온라인 판매하는 회사의 자사몰/스마트스토어/쿠팡
     URL을 등록
   - "자동 찾기" 버튼으로 검색 기반 자동 등록도 가능(특히 자사몰은 정확도가 높고,
     스마트스토어/쿠팡은 검색 특성상 못 찾을 수 있어 그런 경우는 직접 추가해야 함)

③ 전자상거래법 점검 탭
   - 등록한 채널 URL의 페이지 텍스트를 가져와서, Gemini API 키가 있으면
     "AI 자동판정 실행"으로 조문 7개(제13조/17조/21조)별 초안 판정을 받고,
     사람이 검토·수정한 뒤 저장
   - Gemini 키가 없으면 AI 버튼이 비활성화되고, 사람이 직접 판정 입력만 가능

[여러 명이 같이 쓸 때]
- 이 폴더(및 screening.db)를 팀원들과 공유 폴더(예: 회사 클라우드 드라이브)에
  두고 각자 자기 DART 키(+선택적으로 자기 Gemini 키)로 접속하면, 조회 결과가
  같은 DB에 누적됩니다.
- DART 일일 호출 한도(10,000회)와 Gemini 무료 티어 한도는 API 키 1개당 개별로
  적용되므로, 각자 자기 키를 써야 서로 한도를 나눠 쓰지 않습니다.
- 단, screening.db는 SQLite 파일이라 여러 명이 "동시에" 쓰기 작업을 하면 충돌할
  수 있습니다. 동시에 파이프라인을 돌리는 건 피하는 게 안전합니다.
