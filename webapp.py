# -*- coding: utf-8 -*-
"""
webapp.py
업종별 매출 랭킹 + 전자상거래법 점검 로컬 웹앱 (Flask)

app.py(Tkinter 버전)를 대체함 — 이 환경/이 macOS 버전에서 시스템 Tk(8.5)가
너무 오래돼서 키보드/마우스 입력 자체가 전달되지 않는 문제가 있었음(재현 확인됨).
브라우저 기반으로 바꾸면 Mac/Windows 어디서든 브라우저만 있으면 동작하고,
Tk 버전 문제에서 완전히 자유로움.

3개 화면:
  ① 업종 스크리닝   — 업종명/업종코드 입력 -> run_pipeline.py 실행(백그라운드) -> 매출 순위표 -> CSV
  ② 판매채널 관리   — 회사별 자사몰/스마트스토어/쿠팡 URL 등록·조회 (channel_record)
  ③ 전자상거래법 점검 — 채널 페이지 텍스트 가져오기 -> AI 자동판정(선택) -> 사람 검토·확정 저장 (check_result)

로그인 방식:
    회원가입/서버 없이 본인의 DART Open API 키가 곧 접속 ID. 브라우저 세션(쿠키)에
    저장되고, "이 컴퓨터에 키 저장"을 체크하면 ~/.industry_screening/config.json에도
    로컬로 저장됨(다음 실행 때 자동 채워짐, 외부 전송 없음).

    Gemini(Google AI) API 키는 선택 입력 — ③ 탭의 AI 자동판정에만 쓰임. 안 넣으면
    AI 자동판정 버튼이 꺼지고 사람이 직접 판정하는 기존 방식만 사용 가능.
    Gemini는 무료 티어가 있어서(gemini-2.5-flash) 팀원 각자 구글 계정으로 비용 없이
    키를 발급받아 쓸 수 있음 — aistudio.google.com/apikey 에서 발급.

사전 준비:
    pip install flask requests beautifulsoup4 google-genai

실행:
    python webapp.py
    (자동으로 브라우저가 열림. 안 열리면 http://127.0.0.1:5000 직접 접속)
"""

import io
import json
import os
import re
import sqlite3
import subprocess
import sys
import threading
import time
import urllib.parse
import uuid
import webbrowser
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from docx import Document
from flask import (
    Flask, jsonify, redirect, render_template, request, send_file,
    session, url_for, flash,
)
from google import genai
from google.genai import types as genai_types
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import discover_industry_code

GEMINI_MODEL = "gemini-flash-lite-latest"  # 무료 티어 대상 모델(2026-07 기준, gemini-2.5-flash는 신규 계정에 막혀 있어 변경)

BASE_DIR = Path(__file__).parent
DB_PATH = BASE_DIR / "screening.db"
CONFIG_PATH = Path.home() / ".industry_screening" / "config.json"
CHANNELS = ["자사몰", "네이버 스마트스토어", "쿠팡"]

app = Flask(__name__)
app.secret_key = "local-only-industry-screening-tool"  # 로컬 전용 도구라 고정값으로 충분함

RUNS = {}  # run_id -> {"lines": [...], "done": bool, "returncode": int|None}


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def load_saved_config() -> dict:
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}


def load_saved_key() -> str:
    return load_saved_config().get("dart_api_key", "")


def load_saved_gemini_key() -> str:
    return load_saved_config().get("gemini_api_key", "")


def save_keys(dart_key: str, gemini_key: str) -> None:
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    data = {"dart_api_key": dart_key}
    if gemini_key:
        data["gemini_api_key"] = gemini_key
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f)


@app.before_request
def require_login():
    if request.endpoint in ("login", "static"):
        return
    if not session.get("dart_api_key"):
        return redirect(url_for("login"))


# ───────────────────────── 로그인 ─────────────────────────

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        key = request.form.get("key", "").strip()
        gemini_key = request.form.get("gemini_key", "").strip()
        if not key:
            flash("DART API 키를 입력하세요.", "error")
            return render_template(
                "login.html", saved_key=load_saved_key(),
                saved_gemini_key=load_saved_gemini_key(),
            )
        if request.form.get("remember"):
            save_keys(key, gemini_key)
        session["dart_api_key"] = key
        if gemini_key:
            session["gemini_api_key"] = gemini_key
        return redirect(url_for("screening"))
    return render_template(
        "login.html", saved_key=load_saved_key(),
        saved_gemini_key=load_saved_gemini_key(),
    )


@app.route("/logout")
def logout():
    session.pop("dart_api_key", None)
    session.pop("gemini_api_key", None)
    return redirect(url_for("login"))


@app.route("/")
def index():
    return redirect(url_for("screening"))


# ───────────────────────── ① 업종 스크리닝 ─────────────────────────

@app.route("/screening")
def screening():
    return render_template("screening.html", active="screening")


@app.route("/screening/discover", methods=["POST"])
def screening_discover():
    names = [n.strip() for n in request.json.get("names", "").split(",") if n.strip()]
    if not names:
        return jsonify({"error": "이름을 입력하세요."})

    conn = get_conn()
    result = discover_industry_code.run_discovery(
        conn, session["dart_api_key"], names, listed_only=True
    )
    conn.close()

    if result["halted"]:
        return jsonify({"error": f"DART API 오류: {result['halt_message']}"})

    return jsonify({
        "entries": result["entries"],
        "not_found": result["not_found"],
        "recommended": result["recommended_prefix"],
        "distribution": result["distribution"],
    })


@app.route("/screening/run", methods=["POST"])
def screening_run():
    industry = request.json.get("industry", "").strip()
    prefixes = request.json.get("prefixes", "").strip()
    run_id = str(uuid.uuid4())
    RUNS[run_id] = {"lines": [], "done": False, "returncode": None}

    api_key = session["dart_api_key"]
    thread = threading.Thread(
        target=_run_pipeline_thread, args=(run_id, industry, prefixes, api_key), daemon=True
    )
    thread.start()
    return jsonify({"run_id": run_id})


def _run_pipeline_thread(run_id, industry, prefixes, api_key):
    cmd = [sys.executable, str(BASE_DIR / "run_pipeline.py"),
           "--industry", industry, "--prefixes", prefixes]
    env = dict(os.environ, DART_API_KEY=api_key)
    try:
        proc = subprocess.Popen(
            cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, cwd=str(BASE_DIR), env=env,
        )
        for line in proc.stdout:
            RUNS[run_id]["lines"].append(line.rstrip())
        proc.wait()
        RUNS[run_id]["returncode"] = proc.returncode
    except Exception as e:
        RUNS[run_id]["lines"].append(f"오류: {e}")
        RUNS[run_id]["returncode"] = 1
    finally:
        RUNS[run_id]["done"] = True


@app.route("/screening/logs/<run_id>")
def screening_logs(run_id):
    run = RUNS.get(run_id, {"lines": ["알 수 없는 run_id"], "done": True, "returncode": 1})
    return jsonify(run)


@app.route("/screening/ranking")
def screening_ranking():
    industry = request.args.get("industry", "")
    gemini_key = session.get("gemini_api_key")
    conn = get_conn()
    rows, matched_categories, ai_used, error = _resolve_industry_rows(conn, industry, gemini_key)
    conn.close()
    if error:
        return jsonify({"rows": [], "matched_categories": [], "ai_used": ai_used, "error": error})
    return jsonify({
        "rows": [
            {"corp_name": r[0], "category": r[1], "revenue": r[2], "year": r[3]} for r in rows
        ],
        "matched_categories": matched_categories,
        "ai_used": ai_used,
        "error": None,
    })


@app.route("/screening/find_similar", methods=["POST"])
def screening_find_similar():
    """카테고리 텍스트 라벨이 검색어와 달라서 못 찾을 때 쓰는 대안 검색.
    대표 기업 이름을 실제 DART 업종코드로 변환한 뒤, 그 코드로 이미 스크리닝된
    company.dart_industry_code를 직접 대조한다 — 예전에 다른 이름(예: '스마트폰')으로
    스캔해둔 데이터도 같은 업종코드면 그대로 찾아낼 수 있음(텍스트 동의어 사전 불필요).
    """
    rep_company = request.json.get("company", "").strip()
    if not rep_company:
        return jsonify({"error": "대표 기업 이름을 입력하세요."})

    api_key = session["dart_api_key"]
    conn = get_conn()

    cand = conn.execute(
        "SELECT corp_code, corp_name FROM dart_corp_master WHERE corp_name = ?", (rep_company,)
    ).fetchone()
    if not cand:
        cand = conn.execute(
            "SELECT corp_code, corp_name FROM dart_corp_master WHERE corp_name LIKE ? AND stock_code != '' LIMIT 1",
            (f"%{rep_company}%",),
        ).fetchone()
    if not cand:
        conn.close()
        return jsonify({"error": f"'{rep_company}' 이름으로 DART에서 법인을 찾지 못했습니다."})

    corp_code, corp_name = cand
    resp = requests.get(
        "https://opendart.fss.or.kr/api/company.json",
        params={"crtfc_key": api_key, "corp_code": corp_code}, timeout=15,
    )
    data = resp.json()
    if data.get("status") != "000" or not data.get("induty_code"):
        conn.close()
        return jsonify({"error": f"{corp_name}의 업종코드를 DART에서 확인하지 못했습니다."})

    induty_code = data["induty_code"]
    prefix = induty_code[:3]  # 3자리 접두어로 넓게 대조 (3자리/5자리 혼용 신고 대비)

    rows = conn.execute(
        """
        SELECT corp_name, category, dart_revenue_krw, dart_fiscal_year
        FROM company
        WHERE dart_industry_code LIKE ? AND dart_revenue_krw IS NOT NULL
        ORDER BY dart_revenue_krw DESC
        """,
        (f"{prefix}%",),
    ).fetchall()
    conn.close()

    return jsonify({
        "rep_company": corp_name,
        "induty_code": induty_code,
        "prefix": prefix,
        "rows": [
            {"corp_name": r[0], "category": r[1], "revenue": r[2], "year": r[3]} for r in rows
        ],
    })


@app.route("/screening/export")
def screening_export():
    industry = request.args.get("industry", "")
    cmd = [sys.executable, str(BASE_DIR / "export_ranking.py"), "--category", industry]
    subprocess.run(cmd, capture_output=True, text=True, cwd=str(BASE_DIR))
    out_path = BASE_DIR / f"{industry}_ranking.xlsx"
    if not out_path.exists():
        flash("내보낼 데이터가 없습니다.", "error")
        return redirect(url_for("screening"))
    return send_file(
        out_path, as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ───────────────────────── ② 판매채널 관리 ─────────────────────────

# 자동 채널 검색 시 걸러낼 도메인 — 실제 판매채널이 아니라 뉴스/SNS/종합몰 홈/증권정보 등
def _next_channel_record_id(conn, prefix):
    """channel_record_id를 안전하게 채번한다. COUNT(*)+1은 삭제로 개수가 줄면
    기존 id와 충돌할 수 있어서, 전체 id의 최대 숫자 접미사를 기준으로 +1한다."""
    max_num = 0
    for (crid,) in conn.execute("SELECT channel_record_id FROM channel_record").fetchall():
        try:
            num = int(crid.rsplit("-", 1)[-1])
        except ValueError:
            continue
        max_num = max(max_num, num)
    return f"{prefix}-{max_num + 1:04d}"


_AUTO_DISCOVER_BLOCKLIST = (
    "naver.com/", "www.naver.com", "instagram.com", "facebook.com", "youtube.com",
    "wikipedia.org", "namu.wiki", "twitter.com", "x.com", "blog.", "cafe.naver.com",
    "danawa.com", "alphasquare.co.kr", "news.", ".go.kr", "dart.fss.or.kr",
)


def _duckduckgo_search(query, max_results=8):
    resp = requests.get(
        "https://html.duckduckgo.com/html/",
        params={"q": query},
        headers={"User-Agent": "Mozilla/5.0"},
        timeout=15,
    )
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    results = []
    for a in soup.select("a.result__a")[:max_results]:
        href = a.get("href", "")
        qs = urllib.parse.parse_qs(urllib.parse.urlparse(href).query)
        real_url = qs.get("uddg", [None])[0]
        if real_url:
            results.append(real_url)
    return results


def _pick_own_mall(corp_name):
    results = _duckduckgo_search(f"{corp_name} 공식몰")
    for url in results:
        domain = urllib.parse.urlparse(url).netloc
        if any(b in (domain + url) for b in _AUTO_DISCOVER_BLOCKLIST):
            continue
        return url
    return None


def _pick_smartstore(corp_name):
    results = _duckduckgo_search(f"{corp_name} 스마트스토어")
    for url in results:
        # sell.smartstore.naver.com 은 판매자 가입 안내 페이지라 제외, 실제 스토어만 채택
        if "smartstore.naver.com/" in url and "sell.smartstore.naver.com" not in url:
            return url
    return None


def _pick_coupang(corp_name):
    results = _duckduckgo_search(f"{corp_name} 쿠팡")
    for url in results:
        if "coupang.com/vp/products" in url:
            return url  # 실제 상품 페이지 — 가장 신뢰도 높음
    # 특정 상품 페이지가 안 잡히면 검색결과 링크로 대체(모니터링용, 스토어 고유 URL은 아님)
    return f"https://www.coupang.com/np/search?q={urllib.parse.quote(corp_name)}"


@app.route("/channels/auto_discover", methods=["POST"])
def channels_auto_discover():
    company_id = request.json.get("company_id")
    conn = get_conn()
    row = conn.execute(
        "SELECT corp_name FROM company WHERE company_id = ?", (company_id,)
    ).fetchone()
    if not row:
        conn.close()
        return jsonify({"error": "회사를 찾을 수 없습니다."})

    corp_name = re.sub(r"^\(주\)|주식회사\s*|\(주\)$", "", row[0]).strip()
    existing = {
        r[0] for r in conn.execute(
            "SELECT channel FROM channel_record WHERE company_id = ?", (company_id,)
        ).fetchall()
    }

    try:
        candidates = []
        if "자사몰" not in existing:
            url = _pick_own_mall(corp_name)
            if url:
                candidates.append(("자사몰", url))
        if "네이버 스마트스토어" not in existing:
            url = _pick_smartstore(corp_name)
            if url:
                candidates.append(("네이버 스마트스토어", url))
        if "쿠팡" not in existing:
            url = _pick_coupang(corp_name)
            if url:
                candidates.append(("쿠팡", url))
    except Exception as e:
        conn.close()
        return jsonify({"error": f"검색 중 오류: {e}"})

    added = []
    for channel, url in candidates:
        channel_record_id = _next_channel_record_id(conn, "CHN-AUTO")
        conn.execute(
            """
            INSERT INTO channel_record
                (channel_record_id, company_id, channel, store_url, seller_display_name, collected_at)
            VALUES (?, ?, ?, ?, '자동추정-확인필요', datetime('now','localtime'))
            """,
            (channel_record_id, company_id, channel, url),
        )
        added.append({"channel": channel, "url": url})
    conn.commit()
    conn.close()
    return jsonify({"ok": True, "added": added})


@app.route("/channels")
def channels():
    return render_template("channels.html", active="channels")


@app.route("/channels/search")
def channels_search():
    q = request.args.get("q", "").strip()
    conn = get_conn()
    query = """
        SELECT company_id, corp_name FROM company
        WHERE category NOT LIKE '제외%' AND category NOT LIKE '중복%'
    """
    params = []
    if q:
        query += " AND corp_name LIKE ?"
        params.append(f"%{q}%")
    query += " ORDER BY corp_name LIMIT 200"
    rows = conn.execute(query, params).fetchall()
    conn.close()
    return jsonify([{"company_id": r[0], "corp_name": r[1]} for r in rows])


@app.route("/channels/list")
def channels_list():
    company_id = request.args.get("company_id", "")
    conn = get_conn()
    rows = conn.execute(
        "SELECT channel, store_url, seller_display_name FROM channel_record WHERE company_id = ?",
        (company_id,),
    ).fetchall()
    brand_row = conn.execute(
        "SELECT brand_names FROM company WHERE company_id = ?", (company_id,)
    ).fetchone()
    conn.close()
    return jsonify({
        "channels": [
            {"channel": r[0], "store_url": r[1], "seller_display_name": r[2]} for r in rows
        ],
        "brand_names": (brand_row[0] if brand_row else "") or "",
    })


@app.route("/channels/set_brand_names", methods=["POST"])
def channels_set_brand_names():
    data = request.json
    company_id = data.get("company_id")
    brand_names = data.get("brand_names", "").strip()
    conn = get_conn()
    conn.execute(
        "UPDATE company SET brand_names = ?, updated_at = datetime('now','localtime') WHERE company_id = ?",
        (brand_names or None, company_id),
    )
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.route("/channels/auto_discover_brands", methods=["POST"])
def channels_auto_discover_brands():
    company_id = request.json.get("company_id")
    conn = get_conn()
    row = conn.execute(
        "SELECT corp_name, brand_names FROM company WHERE company_id = ?", (company_id,)
    ).fetchone()
    if not row:
        conn.close()
        return jsonify({"error": "회사를 찾을 수 없습니다."})
    corp_name, brand_names_raw = row
    brands = [b.strip() for b in (brand_names_raw or "").split(",") if b.strip()]
    if not brands:
        conn.close()
        return jsonify({"error": "먼저 브랜드명(계열사)을 쉼표로 구분해 입력하고 저장하세요."})

    found = []
    for brand in brands:
        channel_record_id, store_url = _find_own_mall_channel(conn, company_id, corp_name, brand_label=brand)
        found.append({"brand": brand, "url": store_url, "found": bool(channel_record_id)})
    conn.close()
    return jsonify({"ok": True, "results": found})


@app.route("/channels/add", methods=["POST"])
def channels_add():
    data = request.json
    company_id = data.get("company_id")
    url = data.get("url", "").strip()
    channel = data.get("channel")
    name = data.get("name", "").strip()

    if not company_id or not url or channel not in CHANNELS:
        return jsonify({"ok": False, "error": "입력값이 올바르지 않습니다."})

    conn = get_conn()
    channel_record_id = _next_channel_record_id(conn, "CHN-WEB")
    try:
        conn.execute(
            """
            INSERT INTO channel_record
                (channel_record_id, company_id, channel, store_url, seller_display_name, collected_at)
            VALUES (?, ?, ?, ?, ?, datetime('now','localtime'))
            """,
            (channel_record_id, company_id, channel, url, name or None),
        )
        conn.commit()
    except sqlite3.IntegrityError as e:
        return jsonify({"ok": False, "error": str(e)})
    finally:
        conn.close()
    return jsonify({"ok": True})


# ───────────────────────── ③ 전자상거래법 점검 ─────────────────────────

@app.route("/compliance")
def compliance():
    conn = get_conn()
    channel_rows = conn.execute(
        """
        SELECT cr.channel_record_id, c.corp_name, cr.channel, cr.store_url
        FROM channel_record cr JOIN company c ON c.company_id = cr.company_id
        ORDER BY c.corp_name
        """
    ).fetchall()
    article_rows = conn.execute(
        "SELECT article_code, article_desc FROM article_master WHERE is_active = 1 ORDER BY display_order"
    ).fetchall()
    conn.close()

    channel_records = [
        {"channel_record_id": r[0], "corp_name": r[1], "channel": r[2], "store_url": r[3]}
        for r in channel_rows
    ]
    articles = [{"article_code": r[0], "article_desc": r[1]} for r in article_rows]
    return render_template(
        "compliance.html", active="compliance",
        channel_records=channel_records, articles=articles,
        ai_available=bool(session.get("gemini_api_key")),
    )


_CHANNEL_PRIORITY_SQL = (
    "CASE channel WHEN '자사몰' THEN 0 WHEN '네이버 스마트스토어' THEN 1 WHEN '쿠팡' THEN 2 ELSE 3 END"
)
PLATFORM_FALLBACK_LIMIT = 3  # 자사몰 없는 회사는 순위 순으로 이 개수까지만 플랫폼 채널로 대체


def _register_channel(conn, company_id, channel_name, url, seller_display_name="자동추정-확인필요"):
    channel_record_id = _next_channel_record_id(conn, "CHN-AUTO")
    conn.execute(
        """
        INSERT INTO channel_record
            (channel_record_id, company_id, channel, store_url, seller_display_name, collected_at)
        VALUES (?, ?, ?, ?, ?, datetime('now','localtime'))
        """,
        (channel_record_id, company_id, channel_name, url, seller_display_name),
    )
    conn.commit()
    return channel_record_id


def _find_own_mall_channel(conn, company_id, corp_name, brand_label=None):
    """자사몰 채널을 확보한다 (기존 등록 우선, 없으면 자동검색+등록).
    brand_label이 있으면(계열사/브랜드명) 그 브랜드 전용 채널로 검색·등록하고,
    같은 회사 안에서도 브랜드별로 서로 다른 채널을 구분해 여러 개 가질 수 있게 한다.
    반환: (channel_record_id, store_url) 또는 (None, None) — 개수 제한 없음."""
    query = "SELECT channel_record_id, store_url FROM channel_record WHERE company_id = ? AND channel = '자사몰'"
    params = [company_id]
    if brand_label:
        query += " AND seller_display_name = ?"
        params.append(brand_label)
    # brand_label이 없으면 이미 등록된 자사몰이 무엇이든(수동 등록분 포함) 그대로 재사용한다 —
    # brand_label 없는 조회는애초에 브랜드명이 없는 회사에서만 호출되므로 브랜드 채널과 섞일 일이 없다.
    row = conn.execute(query + " LIMIT 1", params).fetchone()
    if row:
        return row

    search_name = brand_label or re.sub(r"^\(주\)|주식회사\s*|\(주\)$", "", corp_name).strip()
    try:
        url = _pick_own_mall(search_name)
    except Exception:
        url = None
    if not url:
        return None, None
    display_name = brand_label if brand_label else "자동추정-확인필요"
    return _register_channel(conn, company_id, "자사몰", url, display_name), url


def _find_platform_channel(conn, company_id, corp_name):
    """자사몰이 없는 회사를 위한 대체 채널(스마트스토어 -> 쿠팡)을 확보한다.
    반환: (channel_record_id, channel, store_url) 또는 (None, None, None)"""
    clean_name = re.sub(r"^\(주\)|주식회사\s*|\(주\)$", "", corp_name).strip()
    for channel_name, picker in (("네이버 스마트스토어", _pick_smartstore), ("쿠팡", _pick_coupang)):
        row = conn.execute(
            "SELECT channel_record_id, store_url FROM channel_record WHERE company_id = ? AND channel = ? LIMIT 1",
            (company_id, channel_name),
        ).fetchone()
        if row:
            return row[0], channel_name, row[1]

        try:
            url = picker(clean_name)
        except Exception:
            url = None
        if not url:
            continue
        return _register_channel(conn, company_id, channel_name, url), channel_name, url
    return None, None, None


def _judge_one_entry(conn, gemini_key, entry, channel_record_id, channel_name, store_url, prefetched_text=None):
    """채널 하나를 수집+AI판정하고 entry에 채워 넣는다. prefetched_text가 있으면 재수집을 건너뛴다."""
    entry.update(channel=channel_name, store_url=store_url, channel_record_id=channel_record_id)

    if prefetched_text is not None:
        text, fetch_error = prefetched_text, None
    else:
        text, _length, fetch_error = _fetch_channel_text(conn, channel_record_id, store_url)
    if fetch_error:
        entry["error"] = f"페이지 텍스트 수집 실패: {fetch_error}"
        return entry

    if not gemini_key:
        entry["error"] = "Gemini API 키가 없어 텍스트만 수집했습니다."
        return entry

    judgments, judge_error = _ai_judge_channel(conn, gemini_key, channel_record_id, text)
    if judge_error:
        entry["error"] = judge_error
        return entry

    entry["judgments"] = judgments
    return entry


def _judge_company(conn, gemini_key, company_id, corp_name, brand_names_raw, revenue=None,
                    rank=None, fallback_state=None):
    """회사 하나(브랜드가 여러 개면 브랜드별로 여러 건)를 채널 확보 -> 수집 -> AI판정까지 처리해서
    entry 리스트를 돌려준다. fallback_state는 {'used': n} 형태의 공유 카운터 —
    여러 회사를 배치로 돌릴 때 플랫폼 대체 한도를 함께 셀 수 있게 한다 (없으면 무제한)."""
    brands = [b.strip() for b in (brand_names_raw or "").split(",") if b.strip()]
    results = []

    if brands:
        # 지주사/계열사 구조 — LG생활건강처럼 본사가 직접 안 팔고 여러 브랜드로 나눠 팔 때
        # 브랜드별로 자사몰을 각각 찾아 전부 점검한다 (플랫폼 대체 없이 자사몰만 시도).
        for brand in brands:
            entry = {
                "rank": rank, "corp_name": f"{corp_name} - {brand}", "revenue": revenue,
                "channel": None, "store_url": None, "channel_record_id": None,
                "error": None, "judgments": [],
            }
            channel_record_id, store_url = _find_own_mall_channel(conn, company_id, corp_name, brand_label=brand)
            if not channel_record_id:
                entry["error"] = f"'{brand}' 브랜드의 자사몰을 찾지 못했습니다."
                results.append(entry)
                continue

            text, _length, fetch_error = _fetch_channel_text(conn, channel_record_id, store_url)
            judged_entry = _judge_one_entry(
                conn, gemini_key, entry, channel_record_id, "자사몰", store_url,
                prefetched_text=(text if not fetch_error else None),
            )
            if not fetch_error and not _brand_ownership_verified(text, corp_name):
                # AI가 이 브랜드를 '{corp_name} 소유'라고 알려줬지만, 실제 페이지에 모회사 이름이
                # 전혀 안 나옴 — OEM/ODM 제조사를 브랜드 소유주로 착각했을 위험이 있어 경고 표시.
                prefix = f"⚠️ '{corp_name}'이(가) 실제로 이 브랜드를 운영하는지 확인 안 됨(자동 추정) — "
                judged_entry["error"] = prefix + (judged_entry["error"] or "판정은 참고용으로만 보세요.")
            results.append(judged_entry)
        return results

    entry = {
        "rank": rank, "corp_name": corp_name, "revenue": revenue,
        "channel": None, "store_url": None, "channel_record_id": None,
        "error": None, "judgments": [],
    }

    # 이미 등록된 채널(타입 무관)이 있으면 그걸 그대로 쓴다 — 사람이 수동으로 바로잡아둔
    # 채널(예: 자사몰이 없어 스마트스토어로 등록해둔 것)을 무시하고 자사몰을 새로 재검색해서
    # 엉뚱한 코퍼레이트 사이트를 다시 만들어내는 걸 막기 위함.
    existing = conn.execute(
        f"""
        SELECT channel_record_id, channel, store_url FROM channel_record
        WHERE company_id = ? ORDER BY {_CHANNEL_PRIORITY_SQL} LIMIT 1
        """,
        (company_id,),
    ).fetchone()
    freshly_discovered = False
    if existing:
        channel_record_id, channel_name, store_url = existing
    else:
        channel_record_id, store_url = _find_own_mall_channel(conn, company_id, corp_name)
        channel_name = "자사몰" if channel_record_id else None
        freshly_discovered = bool(channel_record_id)

    if not channel_record_id:
        if fallback_state is None or fallback_state["used"] < PLATFORM_FALLBACK_LIMIT:
            channel_record_id, channel_name, store_url = _find_platform_channel(conn, company_id, corp_name)
            if channel_record_id and fallback_state is not None:
                fallback_state["used"] += 1
        if not channel_record_id:
            entry["error"] = (
                f"자사몰이 없고 플랫폼 채널 대체 한도({PLATFORM_FALLBACK_LIMIT}곳)를 초과해 건너뜀."
                if fallback_state is not None and fallback_state["used"] >= PLATFORM_FALLBACK_LIMIT
                else "판매채널을 찾지 못했습니다."
            )
            results.append(entry)
            return results

    prefetched_text = None
    if freshly_discovered and gemini_key:
        # 방금 새로 찾은 자사몰이 쇼핑몰이 아니라 회사소개/IR 사이트로 보이면,
        # 지주사/본사가 직접 안 팔고 브랜드로 나눠 파는 경우일 수 있으니 AI에게 실제
        # 소비자 브랜드가 있는지 물어보고, 있으면 브랜드별 점검으로 전환한다.
        text, _length, fetch_error = _fetch_channel_text(conn, channel_record_id, store_url)
        if not fetch_error and _looks_like_corporate_site(text):
            discovered_brands, _brand_error = _discover_brands_via_ai(gemini_key, corp_name)
            if discovered_brands:
                brand_names_value = ", ".join(discovered_brands)
                conn.execute(
                    "UPDATE company SET brand_names=?, updated_at=datetime('now','localtime') WHERE company_id=?",
                    (brand_names_value, company_id),
                )
                conn.commit()
                return _judge_company(
                    conn, gemini_key, company_id, corp_name, brand_names_value,
                    revenue=revenue, rank=rank, fallback_state=fallback_state,
                )
        prefetched_text = text if not fetch_error else None

    results.append(_judge_one_entry(
        conn, gemini_key, entry, channel_record_id, channel_name, store_url, prefetched_text=prefetched_text,
    ))
    return results


@app.route("/compliance/auto_judge_company", methods=["POST"])
def compliance_auto_judge_company():
    company_id = request.json.get("company_id")
    conn = get_conn()
    row = conn.execute(
        "SELECT corp_name, brand_names FROM company WHERE company_id = ?", (company_id,)
    ).fetchone()
    if not row:
        conn.close()
        return jsonify({"error": "회사를 찾을 수 없습니다."})
    corp_name, brand_names_raw = row

    gemini_key = session.get("gemini_api_key")
    results = _judge_company(conn, gemini_key, company_id, corp_name, brand_names_raw)
    conn.close()
    return jsonify({"results": results})


@app.route("/compliance/auto_judge_top", methods=["POST"])
def compliance_auto_judge_top():
    industry = request.json.get("industry", "").strip()
    top_n = int(request.json.get("top_n", 10))
    if not industry:
        return jsonify({"error": "업종명을 입력하세요."})

    gemini_key = session.get("gemini_api_key")
    conn = get_conn()
    rows, matched_categories, ai_used, error = _resolve_industry_rows(conn, industry, gemini_key, limit=top_n)
    if error:
        conn.close()
        return jsonify({"error": error})
    if not rows:
        conn.close()
        return jsonify({"error": f"'{industry}'와 관련된 업종 매출 순위 데이터가 없습니다. 먼저 ①업종 스크리닝을 실행하세요."})

    fallback_state = {"used": 0}
    results = []
    for rank, (corp_name, category, revenue, year, brand_names_raw, company_id) in enumerate(rows, start=1):
        results.extend(_judge_company(
            conn, gemini_key, company_id, corp_name, brand_names_raw,
            revenue=revenue, rank=rank, fallback_state=fallback_state,
        ))

    conn.close()
    return jsonify({
        "industry": industry, "results": results,
        "matched_categories": matched_categories, "ai_used": ai_used,
    })


@app.route("/compliance/export_top")
def compliance_export_top():
    industry = request.args.get("industry", "").strip()
    top_n = int(request.args.get("top_n", 10))
    if not industry:
        flash("업종명이 없습니다.", "error")
        return redirect(url_for("compliance"))

    conn = get_conn()
    gemini_key = session.get("gemini_api_key")
    rows, _matched, _ai_used, _error = _resolve_industry_rows(conn, industry, gemini_key, limit=top_n)
    articles = conn.execute(
        "SELECT article_code, article_desc FROM article_master WHERE is_active = 1 ORDER BY display_order"
    ).fetchall()

    if not rows:
        conn.close()
        flash("내보낼 데이터가 없습니다.", "error")
        return redirect(url_for("compliance"))

    wb = Workbook()
    ws = wb.active
    ws.title = "전자상거래법 점검"
    headers = ["순위", "회사명", "채널", "URL"] + [code for code, _ in articles]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    def append_row(rank, label, cr):
        if not cr:
            ws.append([rank, label, "", ""] + ["" for _ in articles])
            return
        channel_record_id, channel, store_url = cr
        judgment_map = {}
        for code, status, summary in conn.execute(
            "SELECT article_code, status, ai_summary FROM check_result WHERE channel_record_id = ?",
            (channel_record_id,),
        ).fetchall():
            judgment_map[code] = f"{status}" + (f" - {summary}" if summary else "")
        ws.append([rank, label, channel, store_url] + [judgment_map.get(code, "") for code, _ in articles])

    for rank, (corp_name, category, revenue, year, brand_names_raw, company_id) in enumerate(rows, start=1):
        brands = [b.strip() for b in (brand_names_raw or "").split(",") if b.strip()]
        if brands:
            for brand in brands:
                cr = conn.execute(
                    """
                    SELECT channel_record_id, channel, store_url FROM channel_record
                    WHERE company_id = ? AND channel = '자사몰' AND seller_display_name = ? LIMIT 1
                    """,
                    (company_id, brand),
                ).fetchone()
                append_row(rank, f"{corp_name} - {brand}", cr)
            continue

        cr = conn.execute(
            f"""
            SELECT channel_record_id, channel, store_url FROM channel_record
            WHERE company_id = ? ORDER BY {_CHANNEL_PRIORITY_SQL} LIMIT 1
            """,
            (company_id,),
        ).fetchone()
        append_row(rank, corp_name, cr)

    conn.close()

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 32
    for col_idx in range(5, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 26

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"{industry}_전자상거래법점검.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# 클릭하면 사업자정보/판매자정보가 펼쳐지는 흔한 버튼/링크 문구 — 정적 HTML에는 없고
# 자바스크립트로 렌더링된 뒤에야 나타나는 경우가 많아 헤드리스 브라우저로 직접 클릭해봄
_INFO_REVEAL_KEYWORDS = [
    "판매자 정보", "사업자 정보", "사업자정보", "쇼핑몰 정보", "상호명",
]
# 상품 상세페이지 전용 — 청약철회/배송비/특약 같은 정보는 홈이 아니라 개별 상품페이지의
# "상품정보 제공고시" 아코디언 안에 있는 경우가 많아서 따로 펼쳐본다.
_PRODUCT_INFO_REVEAL_KEYWORDS = [
    "상품정보 제공고시", "상품 상세정보", "배송/교환/반품", "구매정보", "상세정보", "필수 표시정보",
]
_PRODUCT_LINK_HINTS = (
    "/goods/", "/goods_view", "/product/", "/products/", "/item/", "/item_view",
    "/vp/products", "/shop/goods", "/detail/", "goodsno=", "productno=", "prdNo=",
)


def _load_and_reveal(page, url, reveal_keywords):
    """페이지를 열고, 무한스크롤 바닥까지 내린 뒤, 정보 펼침 버튼들을 클릭해서
    렌더링된 전체 텍스트를 가져온다."""
    page.goto(url, timeout=20000, wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=5000)
    except Exception:
        pass  # 계속 폴링하는 위젯 등으로 networkidle이 끝내 안 될 수 있음 — 무시하고 진행

    prev_height = 0
    for _ in range(6):
        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(500)
        height = page.evaluate("document.body.scrollHeight")
        if height == prev_height:
            break
        prev_height = height

    for kw in reveal_keywords:
        before_url = page.url
        try:
            loc = page.get_by_text(kw, exact=False).first
            if loc.count() > 0:
                loc.click(timeout=2000)
                page.wait_for_timeout(700)
                if page.url != before_url:
                    # 팝업이 아니라 실제 페이지 이동이었던 경우 — 원래 페이지로 되돌아간다
                    page.go_back(timeout=5000)
                    page.wait_for_timeout(500)
        except Exception:
            if page.url != before_url:
                try:
                    page.go_back(timeout=5000)
                except Exception:
                    pass
            continue

    return page.inner_text("body")


def _find_product_link(page):
    """스토어 홈페이지에서 실제 상품 상세페이지로 보이는 링크 하나를 찾는다."""
    try:
        hrefs = page.eval_on_selector_all("a[href]", "els => els.map(e => e.href)")
    except Exception:
        return None
    for href in hrefs:
        low = href.lower()
        if any(hint in low for hint in _PRODUCT_LINK_HINTS):
            return href
    return None


def _fetch_with_playwright(store_url):
    """자바스크립트로 렌더링되는 페이지(팝업으로 숨겨진 사업자정보 등 포함)를 실제로
    브라우저로 열어서 텍스트를 가져온다. 홈페이지뿐 아니라 실제 상품 상세페이지도 하나 들어가서
    같이 읽는다 — 청약철회 기한/배송비/특약 같은 정보는 상품페이지의 "상품정보 제공고시"에만
    있는 경우가 많기 때문. Playwright/브라우저가 없으면 예외를 던진다."""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(args=["--disable-blink-features=AutomationControlled"])
        try:
            page = browser.new_page(
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
                ),
                viewport={"width": 1366, "height": 900},
            )
            page.add_init_script(
                "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
            )

            home_text = _load_and_reveal(page, store_url, _INFO_REVEAL_KEYWORDS)

            product_url = _find_product_link(page)
            product_text = ""
            if product_url:
                try:
                    product_text = _load_and_reveal(page, product_url, _PRODUCT_INFO_REVEAL_KEYWORDS)
                except Exception:
                    product_text = ""

            text = home_text
            if product_text:
                text += "\n\n[상품 상세페이지]\n" + product_text
        finally:
            browser.close()
    return text


def _fetch_with_requests(store_url):
    """자바스크립트 없이 정적 HTML만 가져온다 (Playwright 실패 시 대체 수단).
    resp.text 대신 resp.content(bytes)를 BeautifulSoup에 넘겨서, requests가 헤더만 보고
    잘못 추측한 인코딩(예: ISO-8859-1) 때문에 한글이 깨지는 걸 막는다 — bs4가 HTML의
    <meta charset> 등을 보고 직접 인코딩을 판별하는 게 더 정확함."""
    resp = requests.get(store_url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
    resp.raise_for_status()
    soup = BeautifulSoup(resp.content, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    return soup.get_text("\n")


_BOT_BLOCK_MARKERS = (
    "access denied", "errors.edgesuite.net", "attention required", "cloudflare",
    "블록되었습니다", "접근이 차단", "reference #",
    "보이는 문자를 입력", "보안문자", "자동입력 방지", "captcha", "are you human",
    "비정상적인 접근",
)


def _looks_bot_blocked(text):
    """Akamai/Cloudflare 등 봇 차단 페이지를 실제 콘텐츠로 착각하지 않도록 감지한다.
    차단 페이지는 보통 아주 짧고 정해진 문구를 담고 있음."""
    if not text or len(text) > 800:
        return False
    lowered = text.lower()
    return any(marker in lowered for marker in _BOT_BLOCK_MARKERS)


def _fetch_channel_text(conn, channel_record_id, store_url):
    """채널 URL의 페이지 텍스트를 가져와 저장한다. (text, length, error) 튜플을 돌려준다.
    먼저 헤드리스 브라우저로 렌더링(팝업 클릭 포함)을 시도하고, 실패하거나 봇 차단 페이지가
    감지되면 정적 HTML(requests)로 대체한다 — 정적 요청은 헤드리스 브라우저보다 봇 차단에
    덜 걸리는 경우가 많음."""
    raw_text = None
    try:
        rendered = _fetch_with_playwright(store_url)
        if not _looks_bot_blocked(rendered):
            raw_text = rendered
    except Exception:
        pass

    if raw_text is None:
        try:
            raw_text = _fetch_with_requests(store_url)
        except Exception as e:
            return None, 0, str(e)

    try:
        text = re.sub(r"\n{3,}", "\n\n", raw_text.strip())[:40000]
        conn.execute(
            """
            UPDATE channel_record
            SET raw_product_detail_text = ?, collected_at = datetime('now','localtime')
            WHERE channel_record_id = ?
            """,
            (text, channel_record_id),
        )
        conn.commit()
        return text, len(text), None
    except Exception as e:
        return None, 0, str(e)


_SHOP_SIGNAL_KEYWORDS = ("장바구니", "구매하기", "주문", "결제", "배송", "적립금", "쿠폰", "리뷰", "품절", "sold out", "add to cart")
_CORPORATE_SIGNAL_KEYWORDS = (
    "ir", "투자정보", "주주총회", "지배구조", "사업보고서", "감사보고서", "채용", "recruit",
    "careers", "investors", "회사소개", "ceo 인사말", "연혁", "esg", "공시",
)


def _brand_ownership_verified(text, corp_name):
    """브랜드 채널로 찾은 페이지에 모회사 이름(핵심 어근)이 실제로 등장하는지 대략 확인한다.
    OEM/ODM 제조사를 AI가 '브랜드 소유'로 착각하는 경우, 그 브랜드 쇼핑몰 어디에도
    실제 제조사(모회사) 이름이 안 나오는 경우가 많아 이걸로 걸러낼 수 있다."""
    if not text:
        return False
    core = re.sub(r"^\(주\)|주식회사\s*|\(주\)$|홀딩스$|그룹$|엔터테인먼트$", "", corp_name).strip()
    if len(core) < 2:
        return True  # 이름이 너무 짧아 비교가 의미 없음 — 통과 처리
    return core in text


def _looks_like_corporate_site(text):
    """쇼핑몰이 아니라 기업 홍보/IR 사이트로 보이는지 대략 판단한다.
    쇼핑 신호(장바구니/결제 등)가 거의 없고 기업 신호(IR/채용/연혁 등)만 여러 개 있으면 그렇다고 본다."""
    if not text:
        return False
    lowered = text.lower()
    shop_hits = sum(1 for kw in _SHOP_SIGNAL_KEYWORDS if kw in lowered)
    corp_hits = sum(1 for kw in _CORPORATE_SIGNAL_KEYWORDS if kw in lowered)
    return shop_hits == 0 and corp_hits >= 2


BRAND_DISCOVERY_SCHEMA = {
    "type": "object",
    "properties": {
        "brands": {"type": "array", "items": {"type": "string"}},
    },
    "required": ["brands"],
}


def _discover_brands_via_ai(gemini_key, corp_name):
    """이 회사가 본사 홈페이지에서 직접 안 팔고 여러 브랜드/자회사를 통해 소비자에게 판매한다면,
    그 실제 브랜드명 목록을 Gemini에게 물어본다. (brands, error) 튜플."""
    if not gemini_key:
        return [], None
    prompt = (
        f'"{corp_name}"이라는 한국 회사에 대해 질문합니다.\n'
        "이 회사가 본사/지주사 홈페이지에서 소비자에게 직접 상품을 판매하지 않고, "
        "'이 회사가 직접 소유·운영하는' 여러 소비자 대상 브랜드나 자회사 쇼핑몰을 통해 판매한다면, "
        "그 실제 브랜드명(소비자에게 익숙한 이름)을 목록으로 알려주세요.\n\n"
        "매우 중요한 주의사항: OEM/ODM(주문자 상표 부착 생산) 제조사처럼, 이 회사가 '제조만 대행해주는 "
        "고객사·거래처의 브랜드'는 절대 포함하지 마세요. 예를 들어 어떤 화장품 제조사가 다른 유명 "
        "브랜드의 화장품을 위탁생산한다고 해서 그 브랜드가 이 회사 소유는 아닙니다. "
        "오직 이 회사가 지분을 소유하거나 자체적으로 만들어 직접 운영하는 브랜드만 포함하세요.\n"
        "본사가 직접 소비자에게 판매하거나, 이 회사가 순수 B2B/제조 대행사이거나, 확실하지 않으면 "
        "빈 배열을 반환하세요."
    )
    try:
        client = genai.Client(api_key=gemini_key)
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=genai_types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=BRAND_DISCOVERY_SCHEMA,
            ),
        )
        data = json.loads(response.text)
    except Exception as e:
        return [], f"Gemini API 호출 실패: {e}"
    return [b.strip() for b in data.get("brands", []) if b.strip()], None


@app.route("/compliance/fetch", methods=["POST"])
def compliance_fetch():
    channel_record_id = request.json.get("channel_record_id")
    conn = get_conn()
    row = conn.execute(
        "SELECT store_url FROM channel_record WHERE channel_record_id = ?",
        (channel_record_id,),
    ).fetchone()

    if not row:
        conn.close()
        return jsonify({"error": "채널을 찾을 수 없습니다."})

    text, length, error = _fetch_channel_text(conn, channel_record_id, row[0])
    conn.close()
    if error:
        return jsonify({"error": error})
    return jsonify({"text": text[:5000], "length": length})


@app.route("/compliance/download_docx")
def compliance_download_docx():
    channel_record_id = request.args.get("channel_record_id", "")
    conn = get_conn()
    row = conn.execute(
        """
        SELECT c.corp_name, cr.channel, cr.store_url, cr.raw_product_detail_text
        FROM channel_record cr JOIN company c ON c.company_id = cr.company_id
        WHERE cr.channel_record_id = ?
        """,
        (channel_record_id,),
    ).fetchone()
    conn.close()

    if not row or not row[3]:
        flash("먼저 '페이지 텍스트 가져오기'로 텍스트를 확보하세요.", "error")
        return redirect(url_for("compliance"))

    corp_name, channel, store_url, raw_text = row
    doc = Document()
    doc.add_heading(f"{corp_name} - {channel}", level=1)
    doc.add_paragraph(store_url)
    doc.add_paragraph("")
    for line in raw_text.split("\n"):
        doc.add_paragraph(line)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    filename = f"{corp_name}_{channel}_원문.docx"
    return send_file(
        buf, as_attachment=True, download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


SIMILAR_CATEGORY_SCHEMA = {
    "type": "object",
    "properties": {
        "matched": {"type": "array", "items": {"type": "string"}},
    },
    "required": ["matched"],
}


def _base_category_labels(conn):
    """company.category에서 '(업종스캔-...)' 같은 괄호 설명을 뗀 순수 라벨 집합을 만든다.
    한 셀에 ' | '로 여러 태그가 붙어있을 수 있어 나눠서 처리."""
    labels = set()
    for (cat,) in conn.execute(
        "SELECT DISTINCT category FROM company WHERE category NOT LIKE '제외%' AND category NOT LIKE '중복%'"
    ).fetchall():
        for part in (cat or "").split(" | "):
            label = re.sub(r"\([^()]*\)\s*$", "", part).strip()
            if label:
                labels.add(label)
    return sorted(labels)


def _find_similar_categories_via_ai(conn, gemini_key, query):
    """검색어와 똑같은 문자열이 없을 때, DB에 이미 있는 업종 라벨 중 의미상 관련 있는 것을
    Gemini에게 골라달라고 해서 돌려준다. (matched_labels, error) 튜플."""
    if not gemini_key:
        return [], "Gemini API 키가 없어 유사 업종 검색을 할 수 없습니다."

    labels = _base_category_labels(conn)
    if not labels:
        return [], None

    prompt = (
        "아래는 회사들을 분류할 때 쓰는 업종 카테고리 라벨 목록입니다.\n"
        f'사용자가 "{query}"라는 검색어로 업종을 찾고 있습니다.\n'
        "목록에서 이 검색어와 의미상 관련 있는 라벨을 전부 골라주세요 "
        "(동의어, 상위/하위 개념, 부분적으로 관련된 것 포함). 관련 있는 게 하나도 없으면 빈 배열을 반환하세요.\n\n"
        "[업종 라벨 목록]\n" + "\n".join(labels)
    )
    try:
        client = genai.Client(api_key=gemini_key)
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=genai_types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=SIMILAR_CATEGORY_SCHEMA,
            ),
        )
        data = json.loads(response.text)
    except Exception as e:
        return [], f"Gemini API 호출 실패: {e}"

    matched = [m for m in data.get("matched", []) if m in labels]
    return matched, None


def _resolve_industry_rows(conn, industry, gemini_key=None, limit=None):
    """업종명으로 매출 랭킹을 조회한다. 직접 LIKE로 안 잡히면 AI 유사업종 검색으로 확장한다.
    반환: (rows, matched_categories, ai_used, error)"""
    query = """
        SELECT corp_name, category, dart_revenue_krw, dart_fiscal_year, brand_names, company_id
        FROM company WHERE category LIKE ? AND dart_revenue_krw IS NOT NULL
        ORDER BY dart_revenue_krw DESC
    """
    params = [f"%{industry}%"]
    if limit:
        query += " LIMIT ?"
        params.append(limit)
    rows = conn.execute(query, params).fetchall()
    if rows:
        return rows, [industry], False, None

    matched, error = _find_similar_categories_via_ai(conn, gemini_key, industry)
    if error:
        return [], [], True, error
    if not matched:
        return [], [], True, None

    conditions = " OR ".join("category LIKE ?" for _ in matched)
    query = f"""
        SELECT corp_name, category, dart_revenue_krw, dart_fiscal_year, brand_names, company_id
        FROM company WHERE dart_revenue_krw IS NOT NULL AND ({conditions})
        ORDER BY dart_revenue_krw DESC
    """
    params = [f"%{m}%" for m in matched]
    if limit:
        query += " LIMIT ?"
        params.append(limit)
    rows = conn.execute(query, params).fetchall()
    return rows, matched, True, None


AI_JUDGE_SCHEMA = {
    "type": "object",
    "properties": {
        "results": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "article_code": {"type": "string"},
                    "status": {"type": "string", "enum": ["R", "Y", "W"]},
                    "summary": {"type": "string"},
                    "confidence": {"type": "number"},
                },
                "required": ["article_code", "status", "summary", "confidence"],
            },
        }
    },
    "required": ["results"],
}


def _ai_judge_channel(conn, gemini_key, channel_record_id, raw_text):
    """raw_text를 Gemini로 조문별 판정해서 check_result에 저장한다. (results, error) 튜플을 돌려준다."""
    articles = conn.execute(
        "SELECT article_code, article_desc FROM article_master WHERE is_active = 1 ORDER BY display_order"
    ).fetchall()
    article_list_text = "\n".join(f"- {code}: {desc}" for code, desc in articles)

    prompt = (
        "아래는 어느 온라인 쇼핑몰 페이지에서 가져온 텍스트입니다. "
        "전자상거래 등에서의 소비자보호에 관한 법률 조문 각각에 대해, "
        "이 텍스트에 해당 내용이 명확히 고지되어 있는지 판정하세요.\n\n"
        "[조문 목록]\n"
        f"{article_list_text}\n\n"
        "[판정 기준]\n"
        "- W: 조문 요구사항이 텍스트에 명확히 고지되어 있음(정상)\n"
        "- Y: 관련 내용이 있긴 하지만 불명확하거나 확인이 더 필요함\n"
        "- R: 조문 요구사항이 텍스트에서 전혀 확인되지 않음(위반소지)\n\n"
        "[웹페이지 텍스트]\n"
        f"{raw_text}\n\n"
        "조문 목록에 있는 모든 조문에 대해 빠짐없이 판정하고, 근거가 되는 한 줄 요약과 "
        "0.0~1.0 사이의 확신도(confidence)를 매기세요."
    )

    try:
        client = genai.Client(api_key=gemini_key)
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=genai_types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=AI_JUDGE_SCHEMA,
            ),
        )
        data = json.loads(response.text)
    except Exception as e:
        return None, f"Gemini API 호출 실패: {e}"

    valid_codes = {code for code, _ in articles}
    results = data.get("results", [])
    for item in results:
        code = item.get("article_code")
        status = item.get("status")
        if status not in ("R", "Y", "W") or code not in valid_codes:
            continue
        conn.execute(
            """
            INSERT INTO check_result
                (channel_record_id, article_code, status, ai_summary,
                 judged_by, ai_confidence, judged_at, reviewed_by_human)
            VALUES (?, ?, ?, ?, ?, ?, datetime('now','localtime'), 0)
            ON CONFLICT(channel_record_id, article_code) DO UPDATE SET
                status = excluded.status,
                ai_summary = excluded.ai_summary,
                judged_by = excluded.judged_by,
                ai_confidence = excluded.ai_confidence,
                judged_at = excluded.judged_at,
                reviewed_by_human = 0
            """,
            (channel_record_id, code, status, item.get("summary", ""), GEMINI_MODEL, item.get("confidence")),
        )
    conn.commit()
    return results, None


@app.route("/compliance/ai_judge", methods=["POST"])
def compliance_ai_judge():
    gemini_key = session.get("gemini_api_key")
    if not gemini_key:
        return jsonify({"error": "Gemini API 키가 설정되어 있지 않습니다. 로그인 화면에서 입력하세요."})

    channel_record_id = request.json.get("channel_record_id")
    conn = get_conn()
    row = conn.execute(
        "SELECT raw_product_detail_text FROM channel_record WHERE channel_record_id = ?",
        (channel_record_id,),
    ).fetchone()
    if not row or not row[0]:
        conn.close()
        return jsonify({"error": "먼저 '페이지 텍스트 가져오기'로 텍스트를 확보하세요."})

    results, error = _ai_judge_channel(conn, gemini_key, channel_record_id, row[0])
    conn.close()
    if error:
        return jsonify({"error": error})
    return jsonify({"ok": True, "judged": len(results), "results": results})


@app.route("/compliance/judgments")
def compliance_judgments():
    channel_record_id = request.args.get("channel_record_id", "")
    conn = get_conn()
    rows = conn.execute(
        "SELECT article_code, status, ai_summary FROM check_result WHERE channel_record_id = ?",
        (channel_record_id,),
    ).fetchall()
    raw = conn.execute(
        "SELECT raw_product_detail_text FROM channel_record WHERE channel_record_id = ?",
        (channel_record_id,),
    ).fetchone()
    conn.close()
    return jsonify({
        "judgments": [{"article_code": r[0], "status": r[1], "ai_summary": r[2]} for r in rows],
        "raw_text": (raw[0][:5000] if raw and raw[0] else ""),
    })


@app.route("/compliance/save", methods=["POST"])
def compliance_save():
    data = request.json
    channel_record_id = data.get("channel_record_id")
    items = data.get("items", [])

    conn = get_conn()
    saved = 0
    for item in items:
        code = item.get("article_code")
        status = item.get("status")
        summary = item.get("summary", "").strip()
        if not code or status not in ("R", "Y", "W"):
            continue
        conn.execute(
            """
            INSERT INTO check_result
                (channel_record_id, article_code, status, ai_summary,
                 judged_by, judged_at, reviewed_by_human, final_status)
            VALUES (?, ?, ?, ?, 'manual-web', datetime('now','localtime'), 1, ?)
            ON CONFLICT(channel_record_id, article_code) DO UPDATE SET
                status = excluded.status,
                ai_summary = excluded.ai_summary,
                final_status = excluded.final_status,
                reviewed_by_human = 1,
                judged_at = datetime('now','localtime')
            """,
            (channel_record_id, code, status, summary, status),
        )
        saved += 1
    conn.commit()
    conn.close()
    return jsonify({"saved": saved})


if __name__ == "__main__":
    if not DB_PATH.exists():
        import init_db as init_db_module
        init_db_module.init_db()

    port = int(os.environ.get("PORT", 5057))
    if not os.environ.get("NO_AUTO_OPEN"):
        threading.Timer(1.0, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)
