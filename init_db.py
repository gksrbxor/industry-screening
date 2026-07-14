# -*- coding: utf-8 -*-
"""
init_db.py
전자상거래법 위반 모니터링 도구 — SQLite 스키마 초기화 스크립트

실행:
    python init_db.py

결과:
    ./screening.db 파일 생성 (이미 있으면 테이블만 없을 때 생성, 기존 데이터는 보존)

테이블 구조 (4개):
    1. article_master   - 조문 마스터 (제13조/17조/21조 각 체크항목)
    2. company           - 회사 단위
    3. channel_record    - 회사 x 판매채널 단위 (크롤링 원본 raw_data 포함)
    4. check_result       - channel_record x 조문 단위 (AI 판정 + 사람 검토 결과)
"""

import sqlite3
from pathlib import Path

DB_PATH = Path(__file__).parent / "screening.db"

SCHEMA_SQL = """
PRAGMA foreign_keys = ON;

-- ─────────────────────────────────────────────
-- 1. 조문 마스터 테이블
--    조항을 코드에 하드코딩하지 않고 여기서 관리.
--    조항 추가/수정 시 이 테이블만 건드리면 됨.
-- ─────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS article_master (
    article_code     TEXT PRIMARY KEY,     -- 예: '제13조①3호'
    article_desc     TEXT NOT NULL,        -- 예: '통신판매업 신고번호 표시'
    law_name         TEXT NOT NULL DEFAULT '전자상거래 등에서의 소비자보호에 관한 법률',
    check_type       TEXT NOT NULL,        -- 'text_presence' | 'legal_judgment' | 'numeric_deadline'
    auto_detectable  INTEGER NOT NULL DEFAULT 1,  -- 1=자동판정 신뢰도 높음, 0=낮음(참고용)
    display_order    INTEGER NOT NULL DEFAULT 0,  -- 엑셀 열 순서
    is_active        INTEGER NOT NULL DEFAULT 1   -- 0으로 두면 사용 중지(삭제 대신)
);

-- ─────────────────────────────────────────────
-- 2. 회사 테이블
-- ─────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS company (
    company_id        TEXT PRIMARY KEY,     -- 'CMP-0001' 형태 권장
    corp_name         TEXT NOT NULL,        -- DART 등록 법인명
    biz_reg_no        TEXT,                 -- 사업자등록번호 (매칭 키), 없으면 NULL
    brand_names       TEXT,                 -- JSON 배열 문자열 예: '["듀얼소닉"]'
    category          TEXT,                 -- 예: '홈뷰티디바이스'

    -- DART 관련 정보
    dart_matched          INTEGER DEFAULT 0,       -- 0/1
    dart_match_method     TEXT,                    -- 'biz_reg_no_exact' | 'llm_estimated' | 'manual'
    dart_match_confidence REAL,                     -- 0.0 ~ 1.0
    dart_industry_code    TEXT,                     -- 표준산업분류코드
    dart_report_source_url TEXT,
    dart_fiscal_year       INTEGER,
    dart_revenue_krw        INTEGER,                -- 회사 전체 매출(전자상거래 특화 아님 — 주석 필수)

    created_at   TEXT NOT NULL DEFAULT (datetime('now', 'localtime')),
    updated_at   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE INDEX IF NOT EXISTS idx_company_biz_reg_no ON company(biz_reg_no);
CREATE INDEX IF NOT EXISTS idx_company_category ON company(category);

-- ─────────────────────────────────────────────
-- 3. 채널별 레코드 테이블 (회사 x 판매채널)
--    raw_data 계열 컬럼 = 크롤러가 긁어온 원본. 절대 가공/수정 금지.
-- ─────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS channel_record (
    channel_record_id      TEXT PRIMARY KEY,   -- 'CHN-0001'
    company_id             TEXT NOT NULL REFERENCES company(company_id) ON DELETE CASCADE,
    channel                TEXT NOT NULL CHECK (channel IN ('자사몰', '네이버 스마트스토어', '쿠팡')),

    store_url                    TEXT,
    seller_display_name          TEXT,   -- 스토어에 표시된 이름 (법인명과 다를 수 있음)
    seller_biz_reg_no_scraped    TEXT,   -- 스토어에서 실제로 긁어온 사업자번호
    biz_reg_no_match             INTEGER,-- company.biz_reg_no 와 일치 여부 (0/1/NULL=미확인)

    -- raw_data: 크롤러 원본, 가공 금지
    raw_html_snapshot_path   TEXT,   -- 로컬 저장 경로 (파일시스템에 원본 HTML 보관)
    raw_product_detail_text  TEXT,
    raw_seller_info_text     TEXT,
    raw_return_policy_text   TEXT,
    collected_at             TEXT,
    crawler_version          TEXT,

    created_at TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE INDEX IF NOT EXISTS idx_channel_company ON channel_record(company_id);
CREATE INDEX IF NOT EXISTS idx_channel_channel ON channel_record(channel);

-- ─────────────────────────────────────────────
-- 4. 조항별 판정 결과 테이블 (channel_record x article)
--    AI 판정과 사람 검토 결과를 분리 보관.
--    reviewed_by_human=0 인 항목은 "확정 아님"으로 취급해야 함.
-- ─────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS check_result (
    check_id            INTEGER PRIMARY KEY AUTOINCREMENT,
    channel_record_id   TEXT NOT NULL REFERENCES channel_record(channel_record_id) ON DELETE CASCADE,
    article_code         TEXT NOT NULL REFERENCES article_master(article_code),

    status               TEXT NOT NULL CHECK (status IN ('R', 'Y', 'W')),  -- R=위반소지 Y=확인필요 W=정상
    ai_summary            TEXT,     -- 엑셀 셀에 들어갈 한 줄 요약
    evidence_excerpt       TEXT,     -- raw_data 중 판정 근거가 된 발췌(짧게)
    source_url             TEXT,

    judged_by             TEXT,      -- 예: 'claude-sonnet-4-6'
    ai_confidence           REAL,     -- 0.0 ~ 1.0
    judged_at               TEXT,

    reviewed_by_human   INTEGER NOT NULL DEFAULT 0,  -- 0/1, 필수 — 사람 검토 여부
    reviewer_name        TEXT,
    reviewer_note          TEXT,
    final_status            TEXT CHECK (final_status IN ('R', 'Y', 'W') OR final_status IS NULL),
    -- final_status가 NULL이면 status(AI 판정)를 잠정값으로 사용.
    -- 사람이 검토 후 확정하면 final_status에 확정값을 넣는다.

    UNIQUE (channel_record_id, article_code)  -- 채널x조항 조합은 유일해야 함(재판정 시 UPDATE)
);

CREATE INDEX IF NOT EXISTS idx_check_channel ON check_result(channel_record_id);
CREATE INDEX IF NOT EXISTS idx_check_article ON check_result(article_code);
CREATE INDEX IF NOT EXISTS idx_check_status ON check_result(status);
CREATE INDEX IF NOT EXISTS idx_check_reviewed ON check_result(reviewed_by_human);
"""

# ─────────────────────────────────────────────
# 조문 마스터 초기 데이터 (지금까지 논의한 7개 체크항목)
# ─────────────────────────────────────────────
ARTICLE_SEED = [
    ("제13조①1호", "상호·대표자 성명 표시", "text_presence", 1, 1),
    ("제13조①2호", "사업자등록번호 표시", "text_presence", 1, 2),
    ("제13조①3호", "통신판매업 신고번호 표시", "text_presence", 1, 3),
    ("제13조①4호", "청약철회 기한·방법 고지", "text_presence", 1, 4),
    ("제13조①6호", "배송비·배송기간 고지", "text_presence", 1, 5),
    ("제17조",     "청약철회 제한 특약의 적법성", "legal_judgment", 0, 6),
    ("제21조",     "청약철회 방해 소지(절차 과다 등)", "legal_judgment", 0, 7),
]


def init_db(db_path: Path = DB_PATH, seed_articles: bool = True) -> None:
    conn = sqlite3.connect(db_path)
    try:
        conn.executescript(SCHEMA_SQL)

        if seed_articles:
            for code, desc, check_type, auto_detect, order in ARTICLE_SEED:
                conn.execute(
                    """
                    INSERT INTO article_master
                        (article_code, article_desc, check_type, auto_detectable, display_order)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(article_code) DO UPDATE SET
                        article_desc=excluded.article_desc,
                        check_type=excluded.check_type,
                        auto_detectable=excluded.auto_detectable,
                        display_order=excluded.display_order
                    """,
                    (code, desc, check_type, auto_detect, order),
                )
        conn.commit()
    finally:
        conn.close()

    print(f"DB initialized at: {db_path}")


def verify(db_path: Path = DB_PATH) -> None:
    conn = sqlite3.connect(db_path)
    try:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")
        tables = [r[0] for r in cur.fetchall()]
        print("Tables:", tables)

        cur.execute("SELECT COUNT(*) FROM article_master")
        print("article_master rows:", cur.fetchone()[0])
    finally:
        conn.close()


if __name__ == "__main__":
    init_db()
    verify()
