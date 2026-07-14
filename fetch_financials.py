# -*- coding: utf-8 -*-
"""
fetch_financials.py
DART Open API — 단일회사 전체 재무제표(fnlttSinglAcntAll.json) 조회 → 매출액 확보

업종 무관 범용 스크립트. company 테이블에 이미 저장된 회사들을 대상으로
매출액(dart_revenue_krw)을 채워서, 최종적으로 매출액 기준 정렬/랭킹을 만들 수 있게 함.

사전 준비:
    1) company 테이블에 대상 회사가 이미 저장되어 있을 것 (filter_by_industry.py 등)
    2) 환경변수 DART_API_KEY 설정
    3) company_id는 'CMP-{DART고유번호}' 형식이어야 함 (filter_by_industry.py의 생성 규칙)

실행:
    python fetch_financials.py                       # 기본: 사업연도 2025, 사업보고서
    python fetch_financials.py --bsns-year 2024
    python fetch_financials.py --limit 20             # 테스트용
    python fetch_financials.py --force                # 이미 조회된 것도 재조회

동작 특징:
    - '제외-'/'중복-' 카테고리로 표시된 회사는 대상에서 자동 제외
    - 연결재무제표(CFS)를 우선 사용하고, 없으면 개별재무제표(OFS)로 대체
    - 해당 연도 사업보고서가 없으면(status='013') 전년도로 1회 자동 재시도
    - 이미 dart_revenue_krw가 채워진 회사는 건너뜀 (재실행하면 이어서 진행, --force로 무시 가능)
"""

import argparse
import os
import re
import sqlite3
import sys
import time
from pathlib import Path

import requests

DB_PATH = Path(__file__).parent / "screening.db"
FINANCIALS_URL = "https://opendart.fss.or.kr/api/fnlttSinglAcntAll.json"
REQUEST_INTERVAL_SEC = 0.3
REVENUE_ACCOUNT_NAMES = {"매출액", "수익(매출액)"}
# 개별 회사 오류가 아니라 전역 상태라 즉시 중단해야 하는 DART 상태코드
# 020=일일 요청 한도 초과, 021=조회 가능 회사 개수 초과, 800=시스템 점검중
HALT_STATUSES = {"020", "021", "800"}


class QuotaExceeded(Exception):
    pass


def get_api_key() -> str:
    key = os.environ.get("DART_API_KEY")
    if not key:
        print("오류: 환경변수 DART_API_KEY 가 설정되어 있지 않습니다.")
        sys.exit(1)
    return key


def get_corp_code(company_id: str):
    m = re.match(r"CMP-(\d{8})$", company_id)
    return m.group(1) if m else None


def get_targets(conn, limit, force, category_like):
    query = """
        SELECT company_id, corp_name FROM company
        WHERE dart_matched = 1
          AND category NOT LIKE '제외%'
          AND category NOT LIKE '중복%'
    """
    params = []
    if category_like:
        query += " AND category LIKE ?"
        params.append(f"%{category_like}%")
    if not force:
        query += " AND dart_revenue_krw IS NULL"
    rows = conn.execute(query, params).fetchall()
    if limit:
        rows = rows[:limit]
    return rows


def fetch_one(api_key: str, corp_code: str, bsns_year: str, reprt_code: str, fs_div: str) -> dict:
    resp = requests.get(
        FINANCIALS_URL,
        params={
            "crtfc_key": api_key,
            "corp_code": corp_code,
            "bsns_year": bsns_year,
            "reprt_code": reprt_code,
            "fs_div": fs_div,
        },
        timeout=20,
    )
    resp.raise_for_status()
    return resp.json()


def extract_revenue(data: dict, fs_div: str):
    items = data.get("list", [])
    for item in items:
        if item.get("sj_div") in ("IS", "CIS") and item.get("account_nm") in REVENUE_ACCOUNT_NAMES:
            amt = (item.get("thstrm_amount") or "").replace(",", "")
            if amt.lstrip("-").isdigit():
                return int(amt)
    return None


def save_result(conn, company_id, revenue, fiscal_year, fs_div, corp_code, reprt_code):
    source_url = (
        f"opendart:fnlttSinglAcntAll?corp_code={corp_code}"
        f"&bsns_year={fiscal_year}&reprt_code={reprt_code}&fs_div={fs_div}"
    )
    conn.execute(
        """
        UPDATE company
        SET dart_revenue_krw = ?, dart_fiscal_year = ?, dart_report_source_url = ?,
            updated_at = datetime('now','localtime')
        WHERE company_id = ?
        """,
        (revenue, int(fiscal_year), source_url, company_id),
    )


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--bsns-year", default="2025", help="사업연도 (기본 2025)")
    parser.add_argument("--reprt-code", default="11011", help="보고서 코드 (기본 11011=사업보고서)")
    parser.add_argument("--limit", type=int, default=None, help="테스트용 최대 조회 건수")
    parser.add_argument("--force", action="store_true", help="이미 조회된 회사도 재조회")
    parser.add_argument(
        "--category-like", default=None,
        help="company.category에 이 문자열이 포함된 회사만 대상으로 함 (예: danawa제조사)",
    )
    args = parser.parse_args()

    api_key = get_api_key()
    conn = sqlite3.connect(DB_PATH)

    targets = get_targets(conn, args.limit, args.force, args.category_like)
    print(f"조회 대상: {len(targets):,}개 (제외/중복 카테고리 및 완료건 자동 제외됨)")

    if not targets:
        print("더 조회할 대상이 없습니다.")
        return

    ok, no_data, error = 0, 0, 0
    for i, (company_id, corp_name) in enumerate(targets, start=1):
        corp_code = get_corp_code(company_id)
        if not corp_code:
            print(f"[{i}/{len(targets)}] {corp_name} 스킵: company_id가 CMP-{{corp_code}} 형식이 아님")
            continue

        year = args.bsns_year
        revenue, used_fs_div, last_message = None, None, None

        try:
            for attempt_year in (year, str(int(year) - 1)):
                for fs_div in ("CFS", "OFS"):  # 연결 우선, 없으면 개별
                    data = fetch_one(api_key, corp_code, attempt_year, args.reprt_code, fs_div)
                    time.sleep(REQUEST_INTERVAL_SEC)
                    if data.get("status") in HALT_STATUSES:
                        raise QuotaExceeded(f"{data.get('status')} {data.get('message')}")
                    if data.get("status") != "000":
                        last_message = data.get("message")
                        continue
                    revenue = extract_revenue(data, fs_div)
                    if revenue is not None:
                        used_fs_div = fs_div
                        year = attempt_year
                        break
                if revenue is not None:
                    break
        except QuotaExceeded as e:
            print(f"\n중단: DART API가 전역 오류를 반환했습니다 ({e})")
            print(f"지금까지 {i - 1:,}건 처리됨. 재실행하면 이어서 진행됩니다.")
            break

        if revenue is None and used_fs_div is None and last_message and "조회된 데이타가 없습니다" not in (last_message or ""):
            print(f"[{i}/{len(targets)}] {corp_name} -> 오류: {last_message}")
            error += 1
        elif revenue is None:
            print(f"[{i}/{len(targets)}] {corp_name} -> 매출액 계정을 찾지 못함")
            no_data += 1
        else:
            save_result(conn, company_id, revenue, year, used_fs_div, corp_code, args.reprt_code)
            conn.commit()
            print(f"[{i}/{len(targets)}] {corp_name} -> {revenue:,}원 ({year}년, {used_fs_div})")
            ok += 1

    print(f"\n누적 결과: 성공 {ok:,}건 / 매출액계정없음 {no_data:,}건 / 오류 {error:,}건")
    conn.close()


if __name__ == "__main__":
    main()
