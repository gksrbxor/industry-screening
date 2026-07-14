# -*- coding: utf-8 -*-
"""
fetch_corp_code.py
DART Open API — 고유번호 전체 다운로드 (corpCode.xml)

사전 준비:
    환경변수 DART_API_KEY 에 발급받은 인증키를 설정해두어야 함
    (예: export DART_API_KEY="발급받은키값")

실행:
    python fetch_corp_code.py

동작:
    1) https://opendart.fss.or.kr/api/corpCode.xml 호출 (zip 파일로 응답옴)
    2) zip 안의 CORPCODE.xml 압축 해제
    3) 파싱해서 screening.db 의 dart_corp_master 테이블에 저장
       (상장사 여부와 무관하게 전체 저장 — 필터링은 다음 단계에서)

주의:
    이 API는 호출 1회로 전체 법인(약 10만개) 목록을 받아온다.
    일일 호출 한도를 거의 소모하지 않으니 부담없이 실행해도 됨.
"""

import io
import os
import sqlite3
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import requests

DB_PATH = Path(__file__).parent / "screening.db"
CORP_CODE_URL = "https://opendart.fss.or.kr/api/corpCode.xml"

CREATE_TABLE_SQL = """
CREATE TABLE IF NOT EXISTS dart_corp_master (
    corp_code    TEXT PRIMARY KEY,   -- DART 고유번호 (8자리)
    corp_name    TEXT NOT NULL,
    stock_code   TEXT,               -- 상장사만 값 있음, 비상장은 빈 문자열
    modify_date  TEXT,
    fetched_at   TEXT NOT NULL DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_dart_corp_name ON dart_corp_master(corp_name);
CREATE INDEX IF NOT EXISTS idx_dart_stock_code ON dart_corp_master(stock_code);
"""


def get_api_key() -> str:
    key = os.environ.get("DART_API_KEY")
    if not key:
        print("오류: 환경변수 DART_API_KEY 가 설정되어 있지 않습니다.")
        print('  Mac/Linux: export DART_API_KEY="발급받은키값"')
        print('  Windows(PowerShell): $env:DART_API_KEY="발급받은키값"')
        sys.exit(1)
    return key


def download_corp_code_xml(api_key: str) -> bytes:
    resp = requests.get(CORP_CODE_URL, params={"crtfc_key": api_key}, timeout=30)
    resp.raise_for_status()

    # 응답이 zip이 아니라 에러 XML/JSON으로 오는 경우(키 오류 등)를 먼저 체크
    if not resp.content.startswith(b"PK"):
        print("오류: zip 파일이 아닌 응답을 받았습니다. 응답 내용:")
        print(resp.content[:500])
        sys.exit(1)

    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        names = zf.namelist()
        xml_name = next((n for n in names if n.upper().endswith(".XML")), None)
        if xml_name is None:
            print("오류: zip 안에 XML 파일이 없습니다. 포함된 파일:", names)
            sys.exit(1)
        return zf.read(xml_name)


def parse_corp_code_xml(xml_bytes: bytes):
    root = ET.fromstring(xml_bytes)
    for item in root.findall("list"):
        yield {
            "corp_code": (item.findtext("corp_code") or "").strip(),
            "corp_name": (item.findtext("corp_name") or "").strip(),
            "stock_code": (item.findtext("stock_code") or "").strip(),
            "modify_date": (item.findtext("modify_date") or "").strip(),
        }


def save_to_db(rows) -> tuple[int, int]:
    conn = sqlite3.connect(DB_PATH)
    try:
        conn.executescript(CREATE_TABLE_SQL)
        total = 0
        listed = 0
        for r in rows:
            if not r["corp_code"]:
                continue
            total += 1
            if r["stock_code"]:
                listed += 1
            conn.execute(
                """
                INSERT INTO dart_corp_master (corp_code, corp_name, stock_code, modify_date)
                VALUES (:corp_code, :corp_name, :stock_code, :modify_date)
                ON CONFLICT(corp_code) DO UPDATE SET
                    corp_name=excluded.corp_name,
                    stock_code=excluded.stock_code,
                    modify_date=excluded.modify_date,
                    fetched_at=datetime('now','localtime')
                """,
                r,
            )
        conn.commit()
        return total, listed
    finally:
        conn.close()


if __name__ == "__main__":
    api_key = get_api_key()
    print("corpCode.xml 다운로드 중...")
    xml_bytes = download_corp_code_xml(api_key)

    print("파싱 및 DB 저장 중...")
    rows = parse_corp_code_xml(xml_bytes)
    total, listed = save_to_db(rows)

    print(f"완료: 전체 {total:,}개 법인 저장 (이 중 상장/등록 종목코드 보유 {listed:,}개)")
    print(f"DB 위치: {DB_PATH}")
    print("다음 단계: fetch_company_overview.py 로 업종코드 조회를 시작하세요.")
