# -*- coding: utf-8 -*-
"""
run_pipeline.py
업종 무관 "매출액 순위" 파이프라인 오케스트레이터.

내부적으로 아래 스크립트들을 순서대로 실행함(각 스크립트는 독립 실행도 가능):
    1) init_db.py                (스키마 준비, 멱등)
    2) fetch_corp_code.py        (전체 법인 목록, 최초 1회만 필요 — 이미 있으면 건너뜀)
    3) fetch_company_overview.py (상장/등록 법인 업종코드 조회, 이어받기 지원)
    4) filter_by_industry.py     (업종코드 필터 → company 테이블 반영, 중복회사 자동감지)
    5) fetch_financials.py       (필터링된 회사들의 매출액 조회)
    6) export_ranking.py         (매출액 내림차순 CSV로 저장)
    7) 콘솔에 순위 요약 출력

--prefixes를 모르면 discover_industry_code.py로 먼저 실제 업종코드를 확인할 것:
    python discover_industry_code.py --listed-only 대표기업1 대표기업2 대표기업3

사용 예:
    python run_pipeline.py --industry "홈뷰티디바이스" --prefixes 2042,271
    python run_pipeline.py --industry "반려동물사료" --prefixes 1080 --dry-run

주의:
    업종코드(--prefixes)가 실제로 원하는 업종과 맞는지는 자동 검증되지 않음.
    처음 돌리는 업종이면 --dry-run으로 먼저 매칭 결과를 육안 확인하고,
    필요하면 후보 기업 몇 곳을 DART에서 직접 조회해 induty_code를 검증한 뒤
    --prefixes를 조정할 것.

    또한 플랫폼(다나와 등) 실판매 데이터와의 교차검증은 업종마다 검색 대상이
    달라서 이 오케스트레이터에 자동화되어 있지 않음 — 필요하면 수동으로 진행.

    매출액은 DART 전체 재무제표 기준 "회사 전체 매출"이며, 세그먼트별 매출이
    아님(DART API가 세그먼트 매출을 제공하지 않음). 참고용으로만 쓸 것.
"""

import argparse
import os
import sqlite3
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).parent
DB_PATH = BASE_DIR / "screening.db"


def run_step(script, script_args, label):
    print(f"\n{'=' * 60}\n[STEP] {label}\n{'=' * 60}")
    cmd = [sys.executable, str(BASE_DIR / script), *script_args]
    result = subprocess.run(cmd)
    if result.returncode != 0:
        print(f"\n오류: {script} 실행 실패 (exit code {result.returncode}). 파이프라인을 중단합니다.")
        sys.exit(result.returncode)


def corp_master_is_populated() -> bool:
    if not DB_PATH.exists():
        return False
    conn = sqlite3.connect(DB_PATH)
    try:
        cur = conn.execute(
            "SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name='dart_corp_master'"
        )
        if cur.fetchone()[0] == 0:
            return False
        return conn.execute("SELECT COUNT(*) FROM dart_corp_master").fetchone()[0] > 0
    finally:
        conn.close()


def print_ranking(category_like):
    conn = sqlite3.connect(DB_PATH)
    rows = conn.execute(
        """
        SELECT corp_name, dart_revenue_krw, dart_fiscal_year
        FROM company
        WHERE dart_revenue_krw IS NOT NULL AND category LIKE ?
        ORDER BY dart_revenue_krw DESC
        """,
        (f"%{category_like}%",),
    ).fetchall()
    conn.close()

    print(f"\n{'=' * 60}\n[결과] 매출액 순위 ({category_like})\n{'=' * 60}")
    if not rows:
        print("매출액이 확인된 회사가 없습니다.")
        return
    print(f"{'순위':<4}{'회사명':<20}{'매출액(원)':>20}   기준연도")
    for i, (name, revenue, year) in enumerate(rows, 1):
        print(f"{i:<4}{name:<20}{revenue:>20,}   {year}")
    print("\n※ 이 매출액은 회사 전체 매출입니다(업종/세그먼트별 매출 아님).")
    print("  DART API는 세그먼트별 매출을 제공하지 않아 참고용으로만 쓸 것.")


def main():
    parser = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("--industry", required=True, help="카테고리 라벨 (예: 홈뷰티디바이스)")
    parser.add_argument("--prefixes", required=True, help="쉼표구분 업종코드 접두어 (예: 2042,271)")
    parser.add_argument("--bsns-year", default="2025", help="매출액 조회 기준 사업연도")
    parser.add_argument("--overview-limit", type=int, default=None, help="업종코드 조회 테스트용 상한")
    parser.add_argument("--refresh-corp-code", action="store_true", help="전체 법인목록을 강제로 다시 받음")
    parser.add_argument(
        "--dry-run", action="store_true",
        help="filter_by_industry를 미리보기만 하고 company 테이블 저장/매출조회는 생략",
    )
    parser.add_argument("--skip-financials", action="store_true", help="매출액 조회 단계 생략")
    parser.add_argument("--skip-export", action="store_true", help="CSV 저장 단계 생략")
    args = parser.parse_args()

    if not os.environ.get("DART_API_KEY"):
        print("오류: 환경변수 DART_API_KEY가 설정되어 있지 않습니다.")
        sys.exit(1)

    run_step("init_db.py", [], "1) 스키마 준비")

    if args.refresh_corp_code or not corp_master_is_populated():
        run_step("fetch_corp_code.py", [], "2) 전체 법인 목록 다운로드")
    else:
        print("\n[SKIP] 2) 전체 법인 목록 — 이미 존재함 (--refresh-corp-code로 강제 갱신 가능)")

    overview_args = []
    if args.overview_limit:
        overview_args += ["--limit", str(args.overview_limit)]
    run_step("fetch_company_overview.py", overview_args, "3) 상장/등록 법인 업종코드 조회")

    filter_args = ["--prefixes", args.prefixes, "--category", args.industry]
    if not args.dry_run:
        filter_args.append("--commit")
    run_step("filter_by_industry.py", filter_args, "4) 업종코드 필터링 → company 테이블 반영")

    if args.dry_run:
        print("\n--dry-run 모드이므로 매출액 조회는 생략합니다.")
        return

    if args.skip_financials:
        print("\n--skip-financials 지정으로 매출액 조회를 생략합니다.")
        return

    run_step(
        "fetch_financials.py",
        ["--bsns-year", args.bsns_year, "--category-like", args.industry],
        "5) 매출액 조회",
    )

    if not args.skip_export:
        run_step(
            "export_ranking.py",
            ["--category", args.industry],
            "6) 매출액 순위 CSV 저장",
        )

    print_ranking(args.industry)


if __name__ == "__main__":
    main()
