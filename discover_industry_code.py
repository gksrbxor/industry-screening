# -*- coding: utf-8 -*-
"""
discover_industry_code.py
새 업종을 스크리닝하기 전에, 그 업종의 대표 기업 몇 곳의 이름을 넣으면
DART에서 실제 신고된 induty_code를 조회해서 run_pipeline.py --prefixes 값을
추천해주는 도구.

표준산업분류 코드는 문서나 기억만으로 추정하면 자주 틀림(이번 프로젝트에서도
홈뷰티디바이스=27219로 추정했다가 실제로는 27199였고, 라면=10613으로 추정했다가
실제로는 108이었음) — 실제 DART 데이터로 검증하는 게 유일하게 믿을 수 있는 방법.

사전 준비:
    fetch_corp_code.py 를 먼저 실행해서 dart_corp_master 가 채워져 있을 것
    환경변수 DART_API_KEY 설정

실행:
    python discover_industry_code.py 농심 오뚜기 삼양식품
    python discover_industry_code.py --listed-only 농심 오뚜기 삼양식품

동작:
    - 이름에 부분일치하는 법인을 dart_corp_master에서 찾음(동명이인 여러 개일 수 있음)
    - 정확히 이름이 일치하는 법인이 있으면 그것만 조회, 없으면 상장사 우선으로 후보를 좁혀 조회
    - 각 후보의 실제 induty_code를 DART company.json으로 조회해서 출력
    - 조회된 induty_code들의 공통 접두어(5자리 -> 4자리 -> 3자리 순)를 자동 추천
"""

import argparse
import os
import sqlite3
import sys
import time
from collections import Counter
from pathlib import Path

import requests

DB_PATH = Path(__file__).parent / "screening.db"
COMPANY_URL = "https://opendart.fss.or.kr/api/company.json"
REQUEST_INTERVAL_SEC = 0.3
HALT_STATUSES = {"020", "021", "800"}


def get_api_key() -> str:
    key = os.environ.get("DART_API_KEY")
    if not key:
        print("오류: 환경변수 DART_API_KEY 가 설정되어 있지 않습니다.")
        sys.exit(1)
    return key


def find_candidates(conn, name, listed_only):
    query = "SELECT corp_code, corp_name, stock_code FROM dart_corp_master WHERE corp_name LIKE ?"
    params = [f"%{name}%"]
    if listed_only:
        query += " AND stock_code != ''"
    rows = conn.execute(query, params).fetchall()

    exact = [r for r in rows if r[1] == name]
    if exact:
        return exact
    listed = [r for r in rows if r[2]]
    return listed if listed else rows[:5]


def suggest_prefix(codes):
    for length in (5, 4, 3):
        counts = Counter(c[:length] for c in codes if len(c) >= length)
        if counts and counts.most_common(1)[0][1] == len(codes):
            return counts.most_common(1)[0][0]
    return None


def run_discovery(conn, api_key, names, listed_only=False):
    """이름 목록을 조회해서 구조화된 결과를 돌려준다 (웹 UI 등에서 재사용).
    반환: {halted, halt_message, entries, not_found, codes, recommended_prefix, distribution}
    entries 항목: {query, corp_name, corp_code, listed, induty_code, error}
    """
    entries = []
    not_found = []
    codes = []

    for name in names:
        candidates = find_candidates(conn, name, listed_only)
        if not candidates:
            not_found.append(name)
            continue

        for corp_code, corp_name, stock_code in candidates:
            resp = requests.get(
                COMPANY_URL, params={"crtfc_key": api_key, "corp_code": corp_code}, timeout=15
            )
            data = resp.json()
            time.sleep(REQUEST_INTERVAL_SEC)

            if data.get("status") in HALT_STATUSES:
                return {
                    "halted": True,
                    "halt_message": f"{data.get('status')} {data.get('message')}",
                    "entries": entries, "not_found": not_found, "codes": codes,
                    "recommended_prefix": None, "distribution": None,
                }
            if data.get("status") != "000":
                entries.append({
                    "query": name, "corp_name": corp_name, "corp_code": corp_code,
                    "listed": bool(stock_code), "induty_code": None, "error": data.get("message"),
                })
                continue

            induty = data.get("induty_code")
            entries.append({
                "query": name, "corp_name": corp_name, "corp_code": corp_code,
                "listed": bool(stock_code), "induty_code": induty, "error": None,
            })
            if induty:
                codes.append(induty)

    recommended_prefix = suggest_prefix(codes) if codes else None
    distribution = None
    if codes and not recommended_prefix:
        distribution = Counter(c[:3] for c in codes).most_common()

    return {
        "halted": False, "halt_message": None,
        "entries": entries, "not_found": not_found, "codes": codes,
        "recommended_prefix": recommended_prefix, "distribution": distribution,
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("names", nargs="+", help="조회할 회사명(공백으로 구분, 여러 개 가능)")
    parser.add_argument("--listed-only", action="store_true", help="상장사만 후보로 검색")
    args = parser.parse_args()

    api_key = get_api_key()
    if not DB_PATH.exists():
        print("오류: screening.db가 없습니다. fetch_corp_code.py를 먼저 실행하세요.")
        sys.exit(1)

    conn = sqlite3.connect(DB_PATH)
    result = run_discovery(conn, api_key, args.names, args.listed_only)
    conn.close()

    for name in result["not_found"]:
        print(f"[{name}] DART에서 이름이 일치하는 법인을 찾지 못함")
    for e in result["entries"]:
        if e["error"]:
            print(f"[{e['corp_name']}] 오류: {e['error']}")
        else:
            listed = "상장" if e["listed"] else "비상장"
            print(f"[{e['corp_name']}] induty_code={e['induty_code']} ({listed}, corp_code={e['corp_code']})")

    if result["halted"]:
        print(f"\n중단: DART API가 전역 오류를 반환했습니다 ({result['halt_message']})")
        sys.exit(1)

    codes = result["codes"]
    if not codes:
        print("\n수집된 업종코드가 없습니다.")
        return

    print(f"\n수집된 업종코드: {codes}")

    prefix = result["recommended_prefix"]
    if prefix:
        print(f"추천: 조회된 {len(codes)}곳 전부 '{prefix}'로 시작함 -> --prefixes {prefix}")
        return

    print("\n조회된 회사들의 업종코드가 완전히 일치하지 않습니다. 3자리 기준 분포:")
    for prefix3, count in result["distribution"]:
        print(f"  {prefix3}: {count}곳")
    print("가장 많이 나온 접두어부터 --prefixes 후보로 검토하세요. (여러 개를 콤마로 넣어도 됨)")
    print("주의: 이렇게 코드가 갈리는 경우, 이 업종은 KSIC 분류가 애매하거나(신생 카테고리)")
    print("      일부 회사가 넓은 상위코드로만 신고했을 가능성이 높습니다 — 매칭 결과를 육안 검토할 것.")


if __name__ == "__main__":
    main()
