# -*- coding: utf-8 -*-
"""
fetch_company_overview.py
DART Open API — 기업개황 조회 (company.json)  → 업종코드(induty_code) 확보

사전 준비:
    1) fetch_corp_code.py 를 먼저 실행해서 dart_corp_master 테이블을 채워둘 것
    2) 환경변수 DART_API_KEY 설정

실행:
    python fetch_company_overview.py                # 기본: 상장/등록 종목코드 보유 법인만 대상
    python fetch_company_overview.py --limit 500     # 테스트용으로 500개만
    python fetch_company_overview.py --all           # 비상장 포함 전체 (일일 한도 초과 위험, 권장 안 함)

동작 특징:
    - 법인 1개당 API 1회 호출 (일일 10,000회 한도 있음 → 스크립트가 자동으로 진행상황 저장)
    - 이미 조회한 corp_code는 건너뜀 (재실행하면 이어서 진행 = 여러 날에 걸쳐 나눠 돌려도 됨)
    - 요청 사이 0.3초 대기 (과도한 연속 호출 방지)
    - 호출 실패/한도초과 시 즉시 중단하고 지금까지 결과는 보존
"""

import argparse
import os
import sqlite3
import sys
import time
from pathlib import Path

import requests

DB_PATH = Path(__file__).parent / "screening.db"
COMPANY_URL = "https://opendart.fss.or.kr/api/company.json"
REQUEST_INTERVAL_SEC = 0.3
# 개별 회사 오류가 아니라 전역 상태라 즉시 중단해야 하는 DART 상태코드
# 020=일일 요청 한도 초과, 021=조회 가능 회사 개수 초과, 800=시스템 점검중
HALT_STATUSES = {"020", "021", "800"}

CREATE_TABLE_SQL = """
CREATE TABLE IF NOT EXISTS dart_company_overview (
    corp_code     TEXT PRIMARY KEY REFERENCES dart_corp_master(corp_code),
    corp_name     TEXT,
    induty_code   TEXT,     -- 표준산업분류코드 (업종코드)
    est_dt        TEXT,     -- 설립일
    adres         TEXT,     -- 주소
    corp_cls      TEXT,     -- Y=유가증권 K=코스닥 N=코넥스 E=기타
    status        TEXT,     -- 'ok' | 'error'
    error_message TEXT,
    fetched_at    TEXT NOT NULL DEFAULT (datetime('now','localtime'))
);
"""


def get_api_key() -> str:
    key = os.environ.get("DART_API_KEY")
    if not key:
        print("오류: 환경변수 DART_API_KEY 가 설정되어 있지 않습니다.")
        sys.exit(1)
    return key


def get_target_corp_codes(conn, include_all: bool, limit):
    already_done = {
        row[0] for row in conn.execute("SELECT corp_code FROM dart_company_overview")
    }

    if include_all:
        query = "SELECT corp_code, corp_name FROM dart_corp_master"
    else:
        query = "SELECT corp_code, corp_name FROM dart_corp_master WHERE stock_code != ''"

    rows = conn.execute(query).fetchall()
    targets = [(c, n) for c, n in rows if c not in already_done]

    if limit:
        targets = targets[:limit]
    return targets


def fetch_one(api_key: str, corp_code: str) -> dict:
    resp = requests.get(
        COMPANY_URL,
        params={"crtfc_key": api_key, "corp_code": corp_code},
        timeout=15,
    )
    resp.raise_for_status()
    return resp.json()


def save_result(conn, corp_code: str, corp_name: str, data: dict):
    status = data.get("status")
    if status == "000":  # DART API 정상 응답 코드
        conn.execute(
            """
            INSERT INTO dart_company_overview
                (corp_code, corp_name, induty_code, est_dt, adres, corp_cls, status)
            VALUES (?, ?, ?, ?, ?, ?, 'ok')
            ON CONFLICT(corp_code) DO UPDATE SET
                induty_code=excluded.induty_code, est_dt=excluded.est_dt,
                adres=excluded.adres, corp_cls=excluded.corp_cls,
                status='ok', fetched_at=datetime('now','localtime')
            """,
            (
                corp_code, data.get("corp_name", corp_name), data.get("induty_code"),
                data.get("est_dt"), data.get("adres"), data.get("corp_cls"),
            ),
        )
    else:
        conn.execute(
            """
            INSERT INTO dart_company_overview (corp_code, corp_name, status, error_message)
            VALUES (?, ?, 'error', ?)
            ON CONFLICT(corp_code) DO UPDATE SET
                status='error', error_message=excluded.error_message,
                fetched_at=datetime('now','localtime')
            """,
            (corp_code, corp_name, data.get("message", "unknown error")),
        )


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--limit", type=int, default=None, help="테스트용 최대 조회 건수")
    parser.add_argument("--all", action="store_true", help="비상장 포함 전체 대상 (권장 안 함)")
    args = parser.parse_args()

    api_key = get_api_key()
    conn = sqlite3.connect(DB_PATH)
    conn.executescript(CREATE_TABLE_SQL)

    targets = get_target_corp_codes(conn, include_all=args.all, limit=args.limit)
    print(f"조회 대상: {len(targets):,}개 (이미 완료된 건은 자동 제외됨)")

    if not targets:
        print("더 조회할 대상이 없습니다. (전부 완료됨)")
        return

    for i, (corp_code, corp_name) in enumerate(targets, start=1):
        try:
            data = fetch_one(api_key, corp_code)

            if data.get("status") in HALT_STATUSES:
                print(f"\n중단: DART API가 전역 오류를 반환했습니다 ({data.get('status')} {data.get('message')})")
                print(f"지금까지 {i - 1:,}건 처리됨. 재실행하면 이어서 진행됩니다.")
                break

            save_result(conn, corp_code, corp_name, data)
            if data.get("status") != "000":
                print(f"[{i}/{len(targets)}] {corp_name} -> 오류: {data.get('message')}")
            elif i % 50 == 0:
                print(f"[{i}/{len(targets)}] 진행 중... (최근: {corp_name}, "
                      f"업종코드={data.get('induty_code')})")
            conn.commit()
        except requests.exceptions.RequestException as e:
            print(f"[{i}/{len(targets)}] {corp_name} 호출 실패: {e}")
            print("네트워크 오류로 중단합니다. 지금까지 결과는 저장되어 있으니 재실행하면 이어서 진행됩니다.")
            break

        time.sleep(REQUEST_INTERVAL_SEC)

    ok_count = conn.execute(
        "SELECT COUNT(*) FROM dart_company_overview WHERE status='ok'"
    ).fetchone()[0]
    err_count = conn.execute(
        "SELECT COUNT(*) FROM dart_company_overview WHERE status='error'"
    ).fetchone()[0]
    print(f"\n누적 결과: 성공 {ok_count:,}건 / 오류 {err_count:,}건")
    conn.close()


if __name__ == "__main__":
    main()
