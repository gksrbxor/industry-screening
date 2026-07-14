# -*- coding: utf-8 -*-
"""
filter_by_industry.py
dart_company_overview 테이블에서 원하는 업종코드(induty_code)에 해당하는 법인만 골라
company 테이블(스키마 2단계에서 만든 본 테이블)로 옮겨담는 스크립트.

업종 무관 범용 스크립트임 — 대상 업종코드 접두어와 카테고리 라벨을 CLI 인자로 받음.
표준산업분류(KSIC) 코드는 신생 카테고리일수록 여러 업종에 애매하게 걸치는 경우가
많으므로(예: 홈뷰티디바이스 = 화장품 제조업 vs 전기장비 제조업 vs 의료기기 제조업),
매번 실행 전에 실제 후보 기업 몇 곳을 DART에서 직접 조회해 induty_code를 검증하고,
실행 후 매칭 결과를 육안으로 검토할 것.

실행:
    # 미리보기만 (DB에 안 씀)
    python filter_by_industry.py --prefixes 2042,271 --category "홈뷰티디바이스"

    # 실제로 company 테이블에 저장
    python filter_by_industry.py --prefixes 2042,271 --category "홈뷰티디바이스" --commit

접두어가 여러 자리수(3자리 vs 5자리)로 섞여 신고되는 경우가 실제로 있어서
(예: 27199로 신고하는 회사도 있고 271로만 신고하는 회사도 있음), 정확히 일치(IN)가
아니라 접두어(LIKE) 매칭으로 감.
"""

import argparse
import sqlite3
from pathlib import Path

DB_PATH = Path(__file__).parent / "screening.db"


def preview(conn, prefixes):
    conditions = " OR ".join("o.induty_code LIKE ?" for _ in prefixes)
    params = [f"{p}%" for p in prefixes]
    rows = conn.execute(
        f"""
        SELECT o.corp_code, o.corp_name, o.induty_code, m.stock_code, o.adres, o.corp_cls
        FROM dart_company_overview o
        JOIN dart_corp_master m ON m.corp_code = o.corp_code
        WHERE o.status = 'ok' AND ({conditions})
        ORDER BY o.induty_code, o.corp_name
        """,
        params,
    ).fetchall()
    return rows


# corp_cls: Y=유가증권 K=코스닥 N=코넥스 E=기타(비상장/구등록 등) — 값이 작을수록 "현재 유효한 상장" 우선
_CORP_CLS_RANK = {"Y": 0, "K": 1, "N": 2, "E": 3}


def _normalize_address(adres):
    # 같은 주소라도 공백 유무가 달라 문자열이 다르게 저장된 경우가 실제로 있음
    # (예: "테크노8로 64(용산동)" vs "테크노8로 64 (용산동)") — 공백 제거 후 비교
    return "".join((adres or "").split())


def detect_duplicates(rows):
    """같은 회사명 + 같은 주소(공백 무시)로 DART에 corp_code가 여러 개 등록된 경우를 찾음
    (상장 시장 이전 등으로 고유번호가 남아있는 경우 실제로 발생함, 예: 코넥스->코스닥 이전상장)."""
    groups = {}
    for corp_code, corp_name, induty_code, stock_code, adres, corp_cls in rows:
        key = (corp_name, _normalize_address(adres))
        groups.setdefault(key, []).append(
            (corp_code, corp_name, induty_code, stock_code, adres, corp_cls)
        )
    return {key: group for key, group in groups.items() if len(group) > 1}


CATEGORY_SEP = " | "
_PROTECTED_PREFIXES = ("제외-", "중복-")  # 이 상태는 항상 그대로 보존(다른 태그를 덧붙이지 않음)


def _merge_category(existing: str, new_tag: str) -> str:
    """한 회사가 여러 업종에 동시에 속할 수 있도록 category를 복수 태그로 관리한다.
    '제외-'/'중복-'로 시작하는 값은 사람/시스템이 의도적으로 내린 판정이므로 절대 건드리지 않고,
    그 외에는 이미 같은 태그가 없을 때만 구분자(CATEGORY_SEP)로 이어붙인다."""
    if not existing:
        return new_tag
    if existing.startswith(_PROTECTED_PREFIXES):
        return existing
    if new_tag in existing:
        return existing
    return f"{existing}{CATEGORY_SEP}{new_tag}"


def commit_to_company_table(conn, rows, category_label, prefixes, duplicate_groups):
    tag = "/".join(prefixes)

    # 중복 그룹별로 "현재 유효한" 1건만 정상 카테고리로 두고 나머지는 중복 표시
    superseded_corp_codes = set()
    for group in duplicate_groups.values():
        ranked = sorted(group, key=lambda r: _CORP_CLS_RANK.get(r[5], 9))
        primary_corp_code = ranked[0][0]
        for corp_code, *_ in ranked[1:]:
            superseded_corp_codes.add((corp_code, primary_corp_code))

    existing_categories = dict(
        conn.execute("SELECT company_id, category FROM company").fetchall()
    )

    for corp_code, corp_name, induty_code, stock_code, adres, corp_cls in rows:
        company_id = f"CMP-{corp_code}"  # DART 고유번호 기반으로 결정적 생성 (재실행해도 같은 ID)
        superseded_by = next(
            (primary for c, primary in superseded_corp_codes if c == corp_code), None
        )
        if superseded_by:
            # 중복 판정은 항상 최우선 — 기존 태그를 덮어써서 랭킹/매출조회에서 확실히 제외되게 함
            category_value = f"중복-{corp_name}(동일주소 다른 corp_code, CMP-{superseded_by} 사용 권장)"
        else:
            new_tag = f"{category_label}(업종스캔-{tag})"
            category_value = _merge_category(existing_categories.get(company_id), new_tag)

        conn.execute(
            """
            INSERT INTO company
                (company_id, corp_name, category,
                 dart_matched, dart_match_method, dart_match_confidence,
                 dart_industry_code)
            VALUES (?, ?, ?, 1, 'dart_industry_scan', 1.0, ?)
            ON CONFLICT(company_id) DO UPDATE SET
                corp_name=excluded.corp_name,
                dart_industry_code=excluded.dart_industry_code,
                category=excluded.category,
                updated_at=datetime('now','localtime')
            """,
            (company_id, corp_name, category_value, induty_code),
        )
    conn.commit()
    return len(superseded_corp_codes)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--prefixes", required=True,
        help="쉼표로 구분한 업종코드 접두어 목록 (예: 2042,271)",
    )
    parser.add_argument(
        "--category", required=True,
        help="company.category에 기록할 업종/카테고리 라벨 (예: 홈뷰티디바이스)",
    )
    parser.add_argument("--commit", action="store_true", help="실제로 company 테이블에 저장")
    args = parser.parse_args()

    prefixes = [p.strip() for p in args.prefixes.split(",") if p.strip()]
    if not prefixes:
        print("오류: --prefixes 에 유효한 업종코드 접두어가 없습니다.")
        return

    conn = sqlite3.connect(DB_PATH)
    rows = preview(conn, prefixes)

    print(f"대상 업종코드 접두어 {prefixes} 매칭 결과: {len(rows)}건\n")
    for corp_code, corp_name, induty_code, stock_code, adres, corp_cls in rows:
        listed = "상장" if stock_code else "비상장"
        print(f"  [{induty_code}] {corp_name} ({listed}, corp_code={corp_code})")

    if not rows:
        print("\n매칭된 법인이 없습니다. fetch_company_overview.py를 먼저 충분히 실행했는지,")
        print("또는 --prefixes가 실제 데이터의 induty_code 형식과 일치하는지 확인하세요.")
        return

    duplicate_groups = detect_duplicates(rows)
    if duplicate_groups:
        print(f"\n[중복 의심] 동일 이름+동일 주소로 corp_code가 여러 개인 그룹 {len(duplicate_groups)}개 발견:")
        for (corp_name, _norm_adres), group in duplicate_groups.items():
            codes = ", ".join(f"{c[0]}(corp_cls={c[5] or '-'})" for c in group)
            print(f"  {corp_name} @ {group[0][4]}: {codes}")
        print("  (코넥스->코스닥 이전상장 등으로 실제로 발생함. --commit 시 자동으로 1건만 정상")
        print("   카테고리로 두고 나머지는 category='중복-...'으로 표시함)")

    if args.commit:
        n_superseded = commit_to_company_table(conn, rows, args.category, prefixes, duplicate_groups)
        print(f"\n{len(rows)}건을 company 테이블에 저장했습니다. (중복 처리 {n_superseded}건)")
        print(f"※ category가 '{args.category}(업종스캔-{'/'.join(prefixes)})'로 표시됩니다.")
        print("  업종코드만으로는 인접 업종(예: 뷰티 무관 의료기기)이 섞일 수 있으니")
        print("  다음 단계(플랫폼 랭킹 크롤링 등과의 교차검증)에서 확인해야 합니다.")
    else:
        print("\n(미리보기 모드입니다. 실제로 저장하려면 --commit 옵션을 붙여 재실행하세요.)")

    conn.close()


if __name__ == "__main__":
    main()
