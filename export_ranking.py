# -*- coding: utf-8 -*-
"""
export_ranking.py
company 테이블에서 특정 카테고리의 매출액 순위를 실제 엑셀(.xlsx) 파일로 내보내는 스크립트.

실행:
    python export_ranking.py --category "홈뷰티디바이스"
    python export_ranking.py --category "홈뷰티디바이스" --out result.xlsx --include-no-revenue
"""

import argparse
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

DB_PATH = Path(__file__).parent / "screening.db"
HEADERS = ["순위", "회사명", "카테고리", "매출액(원)", "기준연도", "업종코드", "매칭방법"]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--category", required=True,
        help="company.category에 포함된 문자열로 필터 (부분일치)",
    )
    parser.add_argument("--out", default=None, help="출력 엑셀 경로 (기본: <category>_ranking.xlsx)")
    parser.add_argument(
        "--include-no-revenue", action="store_true",
        help="매출액 미확인 회사도 포함(순위 칸은 비워두고 맨 아래에 추가)",
    )
    args = parser.parse_args()

    out_path = Path(args.out) if args.out else Path(__file__).parent / f"{args.category}_ranking.xlsx"

    conn = sqlite3.connect(DB_PATH)
    query = """
        SELECT corp_name, category, dart_revenue_krw, dart_fiscal_year,
               dart_industry_code, dart_match_method
        FROM company
        WHERE category LIKE ?
    """
    if not args.include_no_revenue:
        query += " AND dart_revenue_krw IS NOT NULL"
    query += " ORDER BY (dart_revenue_krw IS NULL), dart_revenue_krw DESC"

    rows = conn.execute(query, (f"%{args.category}%",)).fetchall()
    conn.close()

    if not rows:
        print("내보낼 데이터가 없습니다. --category 값이 실제 company.category와 일치하는지 확인하세요.")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "매출액 순위"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    rank = 0
    for corp_name, category, revenue, year, induty_code, method in rows:
        if revenue is not None:
            rank += 1
            rank_display = rank
        else:
            rank_display = None
        ws.append([rank_display, corp_name, category, revenue, year, induty_code, method])

    for col_idx, header in enumerate(HEADERS, start=1):
        width = max(len(header), 12) + 2
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 34

    for row in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        for cell in row:
            cell.number_format = "#,##0"

    wb.save(out_path)

    print(f"저장 완료: {out_path} ({len(rows)}건)")
    print("※ 매출액은 회사 전체 매출이며 업종 세그먼트별 매출이 아닙니다 (DART가 세그먼트 매출을 제공하지 않음).")


if __name__ == "__main__":
    main()
