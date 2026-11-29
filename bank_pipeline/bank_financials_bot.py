#!/usr/bin/env python3
"""
bank_financials_bot.py — 5 банкны (SBM/564, XAC/568, TDB/567, GLMT/562, KHAN/563)
хамгийн сүүлийн улирлын тайланг open.mse.mn-ээс шалгаж, Excel-ээс шинэ бол
татаж бичээд, бусад бүх хуудсыг (Дашборд, Харьцуулалт, CAMELS, Graham Number,
Төрийн банк харьцаа/ногдол ашиг/динамик, чиг хандлагын хуудсууд) автоматаар
шинэчилж LibreOffice-оор дахин тооцоолуулдаг үндсэн цөм модуль.

Мөн quarterly_pipeline.py болон бусад 4 банкны (Капитрон, Ариг, Богд, Транс)
эх сурвалжууд энэ модулийн функцүүдийг (safe_get, write_new_quarter_full,
repoint_snapshot_formulas, update_annualization, add_trend_columns,
rebuild_ttm_formulas, recalc_workbook) нэгдсэн байдлаар ашиглана.

Ажиллуулах:
    pip install requests beautifulsoup4 openpyxl pandas xlrd
    export TELEGRAM_BOT_TOKEN="..."      # (сонголт, өгөхгүй бол Telegram алгасна)
    export TELEGRAM_CHAT_ID="..."
    python3 bank_financials_bot.py docs/Есөн_банк_шинжилгээ.xlsx
    python3 bank_financials_bot.py docs/Есөн_банк_шинжилгээ.xlsx --check
"""
from __future__ import annotations

import copy
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# "Зохистой харьцаа" sheet-ийг бот шинэчлэхгүй (гараар/өөр эх сурвалжаас). True болговол
# update_ratio_sheet ажиллана.
UPDATE_RATIO_SHEET = False

BASE_URL = "https://open.mse.mn"
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)
HEADERS = {
    "User-Agent": UA,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,mn;q=0.8",
    "DNT": "1",
    "sec-ch-ua": '"Chromium";v="131", "Not_A Brand";v="24", "Google Chrome";v="131"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
}

TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.environ.get("TELEGRAM_CHAT_ID", "")

BANKS = {
    "Төрийн банк": {"ticker": "SBM", "id": 564},
    "ХасБанк":     {"ticker": "XAC", "id": 568},
    "ХХБ":         {"ticker": "TDB", "id": 567},
    "Голомт":      {"ticker": "GLMT", "id": 562},
    "Хаан банк":   {"ticker": "KHAN", "id": 563},
}

ALL_BANKS = [
    "Төрийн банк", "ХасБанк", "ХХБ", "Голомт", "Хаан банк",
    "Капитрон", "Ариг банк", "Богд банк", "Транс банк",
]

# Банк тус бүрийн баланс/орлого хуудасны толгой мөр (Excel-ээс баталгаажуулсан)
HEADER_ROW = {
    "Төрийн банк": {"bal": 4, "inc": 4},
    "ХасБанк":     {"bal": 4, "inc": 4},
    "ХХБ":         {"bal": 5, "inc": 4},
    "Голомт":      {"bal": 4, "inc": 4},
    "Хаан банк":   {"bal": 4, "inc": 4},
    "Капитрон":    {"bal": 4, "inc": 4},
    "Ариг банк":   {"bal": 4, "inc": 4},
    "Богд банк":   {"bal": 4, "inc": 4},
    "Транс банк":  {"bal": 4, "inc": 4},
}


# ── 1. HTTP / open.mse.mn сешн токен ба найдвартай таталт ────────────────
def get_session() -> requests.Session:
    """open.mse.mn болон банкны сайтууд ачаалалтай үед timeout/5xx өгдөг тул
    3 удаа автоматаар давтан оролддог Session."""
    session = requests.Session()
    retries = Retry(total=3, backoff_factor=1, status_forcelist=[500, 502, 503, 504])
    session.mount("https://", HTTPAdapter(max_retries=retries))
    session.mount("http://", HTTPAdapter(max_retries=retries))
    session.headers.update(HEADERS)
    return session


_SESSION = get_session()
_MSE_SESSION_TOKEN = ""
_MSE_SEC_ID_RE = re.compile(r"/securities/(\d+)")


def _is_mse_session_required(resp: requests.Response) -> bool:
    if getattr(resp, "status_code", None) != 403:
        return False
    try:
        body = resp.json()
        return isinstance(body, dict) and body.get("status") == "SESSION_REQUIRED"
    except Exception:  # noqa: BLE001
        return False


def _session_request(method: str, url: str, headers: dict, timeout: int, **kwargs):
    """Ердийн (SSL баталгаажуулалттай) хүсэлт; зөвхөн SSLError гарвал verify=False нөөц."""
    fn = getattr(_SESSION, method)
    try:
        return fn(url, headers=headers, timeout=timeout, **kwargs)
    except requests.exceptions.SSLError:
        print(f"  ⚠ SSL гэрчилгээний гинж дутуу — баталгаажуулалтгүйгээр дахин оролдож байна: {url}")
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        kw = dict(kwargs)
        kw["verify"] = False
        return fn(url, headers=headers, timeout=timeout, **kw)


def init_mse_session_token(company_id: int = 564, force: bool = False) -> str:
    """open.mse.mn-ийн X-Session-Token + mseSessionToken cookie авах (fetch_prices.py-ийн
    баталгаажсан протокол)."""
    global _MSE_SESSION_TOKEN
    if _MSE_SESSION_TOKEN and not force:
        return _MSE_SESSION_TOKEN

    page_url = f"{BASE_URL}/securities/{company_id}"
    r_page = _session_request(
        "get",
        page_url,
        headers={
            **HEADERS,
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "none",
            "Sec-Fetch-User": "?1",
            "Upgrade-Insecure-Requests": "1",
        },
        timeout=30,
    )
    r_page.raise_for_status()

    r_tok = _session_request(
        "post",
        f"{BASE_URL}/api/auth/session-token",
        headers={
            **HEADERS,
            "Accept": "*/*",
            "Origin": BASE_URL,
            "Referer": page_url,
            "Sec-Fetch-Dest": "empty",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Site": "same-origin",
        },
        timeout=30,
    )
    r_tok.raise_for_status()

    token = ""
    try:
        payload = r_tok.json()
        if isinstance(payload, dict) and payload.get("success") is True and payload.get("token"):
            token = str(payload["token"])
    except Exception:  # noqa: BLE001
        pass

    if not token:
        token = _SESSION.cookies.get("mseSessionToken", "")
    if token and "mseSessionToken" not in _SESSION.cookies:
        _SESSION.cookies.set("mseSessionToken", token, domain="open.mse.mn", path="/")

    _MSE_SESSION_TOKEN = token
    return token


def safe_get(url: str, **kwargs):
    """Найдвартай HTTP GET:
    1) Хэрэглэгчийн headers + анхдагч HEADERS-ийг зөв нэгтгэнэ.
    2) open.mse.mn/securities/{id}/tab/... хандалтад X-Session-Token автоматаар авч дамжуулна;
       403 SESSION_REQUIRED буцаавал токеноо шинэчлээд 1 удаа дахин оролдоно.
    3) Зөвхөн SSLError гарвал verify=False-ээр дахин оролдоно (timeout-ийг хадгална)."""
    timeout = kwargs.pop("timeout", 30)
    extra_headers = kwargs.pop("headers", None) or {}
    req_headers = {**HEADERS, **extra_headers}

    is_mse = url.startswith(BASE_URL)
    m_id = _MSE_SEC_ID_RE.search(url) if is_mse else None
    comp_id = int(m_id.group(1)) if m_id else 564

    if is_mse and "/tab/" in url:
        try:
            tok = init_mse_session_token(comp_id)
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ open.mse.mn сешн токен авч чадсангүй: {e}")
            tok = ""
        req_headers.setdefault("Referer", f"{BASE_URL}/securities/{comp_id}")
        req_headers.setdefault("X-Requested-With", "XMLHttpRequest")
        if tok:
            req_headers.setdefault("X-Session-Token", tok)

    resp = _session_request("get", url, headers=req_headers, timeout=timeout, **kwargs)

    if is_mse and _is_mse_session_required(resp):
        tok = init_mse_session_token(comp_id, force=True)
        if tok:
            req_headers["X-Session-Token"] = tok
            req_headers.setdefault("Referer", f"{BASE_URL}/securities/{comp_id}")
            resp = _session_request("get", url, headers=req_headers, timeout=timeout, **kwargs)

    return resp


XLS_LINK_RE = re.compile(r"\.xlsx?(?:$|\?)", re.I)


def fetch_quarter_info(company_id: int) -> dict | None:
    """
    /tab/financials хуудаснаас хамгийн сүүлийн (year, quarter) болон тухайн
    блокийн .xls/.xlsx холбоосуудыг авна.
    ⚠️ Эндээс тоон үзүүлэлт авахгүй — зөвхөн улирал ба албан ёсны файлын холбоос.
    """
    url = f"{BASE_URL}/securities/{company_id}/tab/financials"
    resp = safe_get(url)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    blocks = []
    for blk in soup.select(".finance-report-item"):
        h = blk.find("h5")
        heading_text = h.get_text(" ", strip=True) if h else blk.get_text(" ", strip=True)[:120]
        m = re.search(r"(\d{4})\s*Он\s*(\d)\s*Улирал", heading_text, re.I)
        if not m:
            continue
        links = [
            (a["href"] if a["href"].startswith("http") else BASE_URL + a["href"])
            for a in blk.find_all("a", href=True)
            if XLS_LINK_RE.search(a["href"])
        ]
        blocks.append(((int(m.group(1)), int(m.group(2))), heading_text, links))

    if not blocks:
        return None
    top = max(b[0] for b in blocks)
    heads, links = [], []
    for per, htxt, ls in blocks:
        if per == top:
            heads.append(htxt)
            for l in ls:
                if l not in links:
                    links.append(l)
    return {"year": top[0], "quarter": top[1], "heading": " | ".join(heads), "links": links}


def aggregate_npl_categories(raw_labels: dict[str, float]) -> None:
    """
    Монголбанкны стандарт ангиллын дагуу:
        Анхаарал хандуулах зээл = Хугацаа хэтэрсэн зээл
        Чанаргүй зээл = Хэвийн бус + Эргэлзээтэй + Муу зээл
    Аль хэдийн байгаа шошгыг дарахгүй, зөвхөн байхгүй үед л нэмнэ.
    """
    if "Хугацаа хэтэрсэн зээл" in raw_labels and "Анхаарал хандуулах зээл" not in raw_labels:
        raw_labels["Анхаарал хандуулах зээл"] = raw_labels["Хугацаа хэтэрсэн зээл"]

    npl_parts = ["Хэвийн бус зээл", "Эргэлзээтэй зээл", "Муу зээл"]
    if all(p in raw_labels for p in npl_parts) and "Чанаргүй зээл" not in raw_labels:
        raw_labels["Чанаргүй зээл"] = sum(raw_labels[p] for p in npl_parts)


def fetch_full_report(company_id: int) -> dict | None:
    """
    Банкны хавсаргасан АЛБАН ЁСНЫ .xls/.xlsx тайлан файлыг татаж, бүх
    (шошго -> утга) хосыг задална. Түр файлыг try...finally-аар заавал цэвэрлэнэ.
    """
    qinfo = fetch_quarter_info(company_id)
    links = (qinfo or {}).get("links") or []
    if not links:
        url = f"{BASE_URL}/securities/{company_id}/tab/financials"
        resp = safe_get(url)
        resp.raise_for_status()
        matches = re.findall(r'href=["\']([^"\']*\.xlsx?(?:\?[^"\']*)?)["\']', resp.text, re.IGNORECASE)
        if not matches:
            return None
        links = [m if m.startswith("http") else BASE_URL + m for m in matches[:1]]

    link = links[0]
    print(f"  ℹ Албан ёсны тайлан файл: {link}")

    file_resp = safe_get(link, timeout=60)
    file_resp.raise_for_status()
    clean_link = link.lower().split("?")[0]
    suffix = ".xlsx" if clean_link.endswith(".xlsx") else ".xls"
    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix, prefix=f"mse_{company_id}_") as tf:
            tf.write(file_resp.content)
            tmp_path = tf.name
        raw_labels: dict[str, float] = {}
        with pd.ExcelFile(tmp_path) as xls:
            for sheet in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet, header=None)
                extract_sheet_labels(df, raw_labels)
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    aggregate_npl_categories(raw_labels)
    return {"raw_labels": raw_labels, "source": link}


CYRILLIC_RE = re.compile(r"[А-Яа-яЁёӨөҮү]")


def parse_numeric_cell(v):
    """Тоо (int/float) эсвэл нүдэнд бичигдсэн тоон текстийг (таслалтай,
    хаалтанд сөрөг, зураас/em-dash хоосон гэх мэт) бодит float болгоно."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if pd.notna(v) else None
    if isinstance(v, str):
        s = v.strip()
        if s in ("", "-", "—", "***", "N/A"):
            return None
        neg = s.startswith("(") and s.endswith(")")
        s2 = s.strip("()").replace(",", "").replace(" ", "").replace("\u202f", "").replace("\xa0", "").replace("%", "")
        try:
            val = float(s2)
        except ValueError:
            return None
        return -val if neg else val
    return None


def extract_sheet_labels(df, raw_labels: dict[str, float]) -> None:
    """Нэг sheet-ийн (DataFrame) бүх мөрөөс (шошго -> баруун талын утга) хосыг
    олж raw_labels-д нэмнэ (эхний давталтыг хадгална)."""
    n_rows, n_cols = df.shape
    seen_norm = {normalize_row_label(k) for k in raw_labels}
    for r in range(n_rows):
        row = df.iloc[r]
        label, label_col = None, None
        for c in range(n_cols):
            v = row.iloc[c]
            if isinstance(v, str):
                text = v.strip()
                if len(text) > 3 and CYRILLIC_RE.search(text):
                    label = re.sub(r"\s+", " ", text.replace("\n", " ")).strip()
                    label_col = c
                    break
        if label is None:
            continue

        value = None
        for c in range(n_cols - 1, label_col, -1):
            val = parse_numeric_cell(row.iloc[c])
            if val is not None:
                value = val
                break
        if value is None:
            continue

        norm_label = normalize_row_label(label)
        if norm_label in SECTION_HEADER_LABELS or norm_label in seen_norm:
            continue
        seen_norm.add(norm_label)
        if label not in raw_labels:
            raw_labels[label] = value


GOLOMT_SITE_URL = "https://www.golomtbank.com/investor-relations/season-report"
_GOLOMT_HDR = "Аудитлагдаагүй санхүүгийн хураангуй тайлан"
_GOLOMT_RATIOS = [
    ("Нэгдүгээр зэрэглэлийн өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын зохистой харьцаа",
     r"Нэгдүгээр зэрэглэлийн өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын зохистой харьцаа.*?\s(\d+\.\d+)%"),
    ("Өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын харьцаа",
     r"Өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын зохистой харьцаа.*?\s(\d+\.\d+)%"),
    ("Төлбөр түргэн гүйцэтгэх чадварын үзүүлэлт",
     r"Төлбөр түргэн гүйцэтгэх чадварын үзүүлэлт.*?\s(\d+\.\d+)%"),
    ("Гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа (нэгж валютаар)",
     r"Гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа \(нэгж валютаар\).*?\s(\d+\.\d+)%"),
    ("Гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа (нийт)",
     r"Гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа \(нийт\).*?\s(\d+\.\d+)%"),
]
_GOLOMT_ITEM_RE = re.compile(
    r"([А-Яа-яӨөҮүЁё][^()\d]*?(?:\([^)\d]*\))?)\s+(\(?-?\d[\d,]*(?:\.\d+)?\)?|-)(?=\s|$)")


def golomt_site_dates(text: str) -> list[str]:
    """Голомт банкны IR хуудсанд байгаа бүх улирлын огноо (YYYY/MM/DD)."""
    t = re.sub(r"\s+", " ", text)
    return sorted(set(re.findall(rf"{_GOLOMT_HDR} (\d{{4}}/\d{{2}}/\d{{2}})", t)))


def parse_golomt_site_text(text: str, date_label: str) -> dict[str, float]:
    """golomtbank.com/investor-relations/season-report хуудасны текстээс тухайн
    огнооны (YYYY/MM/DD) баланс + орлого + зохистой харьцааг (шошго -> утга) болгоно."""
    t = re.sub(r"\s+", " ", text)
    start = t.find(f"{_GOLOMT_HDR} {date_label}")
    if start < 0:
        return {}
    nxt = t.find(_GOLOMT_HDR, start + 10)
    block = t[start: nxt if nxt > 0 else None]
    out: dict[str, float] = {}
    for chunk in re.split(r"\s(?=\d+(?:\.\d+)*\.?\s+[А-Яа-яӨөҮүЁё])", block):
        chunk = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", chunk.strip())
        if "зохистой харьцааны шалгуур" in chunk or "Нэгдүгээр зэрэглэлийн" in chunk:
            continue
        for lab, val in _GOLOMT_ITEM_RE.findall(chunk):
            lab = lab.strip(" ,")
            v = parse_numeric_cell(val)
            if v is None or len(lab) < 4 or lab in out:
                continue
            out[lab] = v
    for key, pat in _GOLOMT_RATIOS:
        m = re.search(pat, block)
        if m:
            out[key] = float(m.group(1))
    return out


def fetch_golomt_site(date_label: str | None = None) -> tuple[str, dict[str, float]] | None:
    """Голомтын IR хуудаснаас (date_label эсвэл хамгийн сүүлийн) улирлын өгөгдлийг татна."""
    resp = safe_get(GOLOMT_SITE_URL)
    resp.raise_for_status()
    text = BeautifulSoup(resp.text, "html.parser").get_text(" ", strip=True)
    dates = golomt_site_dates(text)
    if not dates:
        return None
    d = date_label or dates[-1]
    data = parse_golomt_site_text(text, d)
    return (d, data) if data else None


def quarter_end_date(year: int, quarter: int) -> str:
    """Улирлын дугаараас Excel-ийн огнооны багана нэр (YYYY/MM/DD, 4-р улирал '*') үүсгэнэ."""
    month_day = {1: "03/31", 2: "06/30", 3: "09/30", 4: "12/31"}[quarter]
    suffix = "*" if quarter == 4 else ""
    return f"{year}/{month_day}{suffix}"


# ── 2. Excel файл дахь сүүлийн огноог олох ──────────────────────────────
def get_excel_last_date(ws, header_row: int) -> tuple[str, int]:
    """(сүүлийн хоосон биш огнооны текст, тэр баганы индекс) буцаана.
    Төгсгөлд нь санамсаргүй хоосон загвартай багана үлдсэн байсан ч алгасна."""
    for c in range(ws.max_column, 1, -1):
        val = ws.cell(header_row, c).value
        if val is not None and str(val).strip() != "":
            return str(val).strip(), c
    return "", ws.max_column


def infer_scale_factor(new_val: float, prev_val: float | None, tolerance_mult: float = 1.0) -> float | None:
    """Шинэ утгыг өмнөх улирлын яг тухайн мөрийн утгатай харьцуулж нэгжийн
    (1 / 1,000 / 1,000,000) зөрүүг автоматаар тодорхойлно."""
    if prev_val is None or prev_val == 0 or new_val is None or new_val == 0:
        return 1.0
    ratio = abs(new_val) / abs(prev_val)
    for divisor in (1.0, 1_000.0, 1_000_000.0):
        if 0.1 <= (ratio / divisor) <= 8.0 * tolerance_mult:
            return divisor
    return None


def copy_cell_style(src_cell, target_cell):
    """Өмнөх баганын фонт/хүрээ/дэвсгэр/тооны формат/зэрэгцүүлэлтийг хуулна."""
    if src_cell.has_style:
        target_cell.font = copy.copy(src_cell.font)
        target_cell.border = copy.copy(src_cell.border)
        target_cell.fill = copy.copy(src_cell.fill)
        target_cell.number_format = src_cell.number_format
        target_cell.alignment = copy.copy(src_cell.alignment)


# ── 3. Excel рүү шинэ баганыг бичих (БҮРЭН хувилбар) ─────────────────────
def normalize_row_label(s: str) -> str:
    """Excel-ийн мөрийн шошго болон API-ийн шошгыг харьцуулахын өмнө норчигжуулна."""
    s = re.sub(r"^[\d.\s]+", "", str(s))
    s = re.sub(r"\s*\([\d+\-*/\s]+\)\s*$", "", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    s = s.replace(",", "").replace(";", "")
    s = re.sub(r"\s+", " ", s).strip()
    s = s.replace("өгөөж /roa/", "roa").replace("өгөөж /roe/", "roe")
    s = s.replace("сб-д", "санхүүгийн байгууллагад").replace("сб-аас", "санхүүгийн байгууллагаас")
    s = s.replace(" сб ", " санхүүгийн байгууллага ")
    s = s.replace("банк санхүүгийн байгууллагаас татсан", "банкнаас татсан")
    s = s.replace("банк санхүүгийн байгууллагад байршуулсан", "банк байгууллагад байршуулсан")
    s = s.replace("хо-ын", "хөрөнгө оруулалтын")
    s = s.replace("тайлант хугацааны нийт дэлгэрэнгүй орлогын дүн", "тайлант үеийн нийт орлого")
    s = s.replace("тайлант үеийн нийт дэлгэрэнгүй орлого", "тайлант үеийн нийт орлого")
    s = s.replace("зээлд хуримтлуулж тооцсон хүүгийн авлага", "хуримтлуулсан хүүгийн авлага")
    s = s.replace("орлогын татварын зардал", "орлогын татвар (нийт)")
    s = s.replace("өөрийн хөрөнгийн дүн", "нийт өөрийн хөрөнгө")
    s = s.replace("тайлант хугацааны нийт орлогын дүн", "тайлант үеийн нийт орлого")
    return s


SECTION_HEADER_LABELS = {
    "хөрөнгө", "өр төлбөр", "өөрийн хөрөнгө", "орлого, зардал",
    "тэнцлийн гадуурх данс", "үзүүлэлт",
}


def scan_sheet_labels(ws, header_row: int) -> dict[str, int]:
    """Тухайн хуудсанд байгаа бүх (норчигжсон шошго -> мөр дугаар)-ыг буцаана."""
    labels = {}
    for r in range(header_row + 1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v and str(v).strip():
            norm = normalize_row_label(v)
            if norm in SECTION_HEADER_LABELS:
                continue
            labels[norm] = r
    return labels


NON_CURRENCY_HINTS = ("roa", "roe", "eps", "p/e", "зохистой харьцаа", "хувьцааны тоо",
                       "хувьцаа тоо", "ширхэг")


def _is_non_currency_label(norm: str) -> bool:
    return any(h in norm for h in NON_CURRENCY_HINTS)


def adapt_aggregates(raw_labels: dict, sheet_labels: dict) -> dict:
    """Эх тайлангийн мөрүүдийг тухайн sheet-ийн бүтцэд тааруулан нэгтгэнэ."""
    out = dict(raw_labels)
    parts = ["Бусад санхүүгийн өр төлбөр", "Бусад санхүүгийн бус өр төлбөр"]
    deriv = "Дериватив санхүүгийн өр төлбөр"
    has_other = "бусад өр төлбөр" in sheet_labels
    if has_other and "Бусад өр төлбөр" not in out and all(p in out for p in parts):
        if "дериватив санхүүгийн өр төлбөр" not in sheet_labels and deriv in out:
            parts = parts + [deriv]
        out["Бусад өр төлбөр"] = sum(out[p] for p in parts)

    no_overdue_row = ("хугацаа хэтэрсэн зээл" not in sheet_labels
                      and "анхаарал хандуулах зээл" not in sheet_labels)
    if (no_overdue_row and "чанаргүй зээл (npl)" in sheet_labels
            and "Хугацаа хэтэрсэн зээл" in out and "Хэвийн зээл" in out):
        out["Хэвийн зээл"] = out["Хэвийн зээл"] + out["Хугацаа хэтэрсэн зээл"]
    return out


def write_new_quarter_full(ws, header_row: int, new_col: int, date_label: str,
                           raw_labels: dict[str, float | None],
                           cumulative_flow: bool = False) -> tuple[list[str], list[str]]:
    """Эх сурвалжаас ирсэн бүх (шошго -> утга)-г Excel-ийн мөрүүдэд тааруулж бичнэ.
    Баганын өргөн болон 'Үзүүлэлт' дэд огнооны толгойг (ӨР ТӨЛБӨР, ӨӨРИЙН ХӨРӨНГӨ)
    хамт бөглөнө."""
    prev_col = new_col - 1
    header_cell = ws.cell(header_row, new_col, value=date_label)
    copy_cell_style(ws.cell(header_row, prev_col), header_cell)

    prev_let, new_let = col_letter(prev_col), col_letter(new_col)
    if prev_let in ws.column_dimensions and ws.column_dimensions[prev_let].width:
        ws.column_dimensions[new_let].width = ws.column_dimensions[prev_let].width

    # Дэд огнооны толгой мөрүүдийг ("Үзүүлэлт") хамт бөглөх
    for r in range(header_row + 1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip() == "Үзүүлэлт":
            sub_cell = ws.cell(r, new_col, value=date_label)
            copy_cell_style(ws.cell(r, prev_col), sub_cell)

    sheet_labels = scan_sheet_labels(ws, header_row)
    raw_labels = adapt_aggregates(raw_labels, sheet_labels)
    norm_api = {api_label: normalize_row_label(api_label) for api_label in raw_labels
                if raw_labels[api_label] is not None}

    def plausibility(row: int, api_label: str) -> tuple:
        val = raw_labels[api_label]
        norm = norm_api[api_label]
        if _is_non_currency_label(norm):
            return (1, 0.0)
        prev_val = ws.cell(row, prev_col).value
        prev_val = prev_val if isinstance(prev_val, (int, float)) else None
        if val == 0:
            return (0, 0.0)
        if prev_val in (None, 0):
            return (2, 0.0)
        if (val > 0) != (prev_val > 0):
            return (0, 0.0)
        factor = infer_scale_factor(val, prev_val, tolerance_mult=3.0 if cumulative_flow else 1.0)
        if factor is None:
            return (0, 0.0)
        return (2, -abs(val / factor - (prev_val or 0)))

    candidates_by_row: dict[int, list[tuple[str, int, int]]] = {}
    for api_label, norm in norm_api.items():
        row = sheet_labels.get(norm)
        if row is not None:
            candidates_by_row.setdefault(row, []).append((api_label, 2, len(norm.split())))
            continue

        for sheet_norm, r in sheet_labels.items():
            if norm and (norm in sheet_norm or sheet_norm in norm) and len(norm) > 4:
                candidates_by_row.setdefault(r, []).append((api_label, 1, len(norm.split())))

        api_words = set(norm.split())
        if len(api_words) >= 2:
            for sheet_norm, r in sheet_labels.items():
                sheet_words = set(sheet_norm.split())
                if len(sheet_words) < 2:
                    continue
                overlap_words = api_words & sheet_words
                if len(overlap_words) < 2:
                    continue
                if len(overlap_words) / len(sheet_words) >= 0.85:
                    candidates_by_row.setdefault(r, []).append((api_label, 0, len(norm.split())))

    row_for_label: dict[str, int] = {}
    for row, cands in candidates_by_row.items():
        best = max(cands, key=lambda c: (c[1], plausibility(row, c[0])[0], -c[2], plausibility(row, c[0])[1]))
        row_for_label[best[0]] = row

    _factors = []
    for _lbl, _row in row_for_label.items():
        if _is_non_currency_label(norm_api[_lbl]):
            continue
        _pv = ws.cell(_row, prev_col).value
        if isinstance(_pv, (int, float)) and _pv != 0 and raw_labels[_lbl] != 0:
            _f = infer_scale_factor(raw_labels[_lbl], _pv, tolerance_mult=3.0 if cumulative_flow else 1.0)
            if _f is not None:
                _factors.append(_f)
    default_factor = Counter(_factors).most_common(1)[0][0] if _factors else 1.0

    written = []
    for api_label, row in row_for_label.items():
        val = raw_labels[api_label]
        norm = norm_api[api_label]
        final_val = val
        if not _is_non_currency_label(norm):
            prev_val = ws.cell(row, prev_col).value
            prev_val = prev_val if isinstance(prev_val, (int, float)) else None
            if prev_val in (None, 0):
                target_cell = ws.cell(row, new_col, value=val / default_factor)
                copy_cell_style(ws.cell(row, prev_col), target_cell)
                written.append(api_label)
                continue
            if prev_val is not None and prev_val != 0 and val != 0 and (val > 0) != (prev_val > 0):
                continue
            factor = infer_scale_factor(val, prev_val, tolerance_mult=3.0 if cumulative_flow else 1.0)
            if factor is None:
                continue
            final_val = val / factor
        target_cell = ws.cell(row, new_col, value=final_val)
        copy_cell_style(ws.cell(row, prev_col), target_cell)
        written.append(api_label)

    all_sheet_rows = set(sheet_labels.values())
    still_empty_rows = all_sheet_rows - {row_for_label[l] for l in written}
    still_empty_labels = [k for k, v in sheet_labels.items() if v in still_empty_rows]
    return written, still_empty_labels


# ── 4. LibreOffice-оор бүх томьёог дахин тооцоолуулах ───────────────────
def find_soffice_binary() -> str | None:
    """Linux, macOS, Windows аль ч дээр LibreOffice-ийг автоматаар олно."""
    binary = shutil.which("soffice") or shutil.which("soffice.exe") or shutil.which("libreoffice")
    if binary:
        return binary
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


_RECALC_MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()
      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>"""


def recalc_workbook(path: str, timeout: int = 120) -> bool:
    """LibreOffice headless-ээр бүх томьёог дахин тооцоолуулж хадгална.
    Амжилттай бол True, олдсонгүй/алдаа гарвал False буцаана."""
    soffice_path = find_soffice_binary()
    if soffice_path is None:
        print("  ⚠ 'soffice' (LibreOffice) олдсонгүй.")
        print("    Debian/Ubuntu: sudo apt install libreoffice-calc")
        print("    macOS: brew install --cask libreoffice")
        print("    Windows: https://www.libreoffice.org/download/ -ээс суулгана уу")
        print("    Эсвэл файлыг гараар нээгээд Ctrl+Shift+F9 дараад хадгална уу.")
        return False

    abs_path = str(Path(path).resolve())
    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile_dir:
        profile_url = Path(profile_dir).as_uri()
        subprocess.run(
            [soffice_path, "--headless", "--terminate_after_init",
             f"-env:UserInstallation={profile_url}"],
            capture_output=True, timeout=30,
        )
        macro_dir = Path(profile_dir) / "user" / "basic" / "Standard"
        macro_dir.mkdir(parents=True, exist_ok=True)
        (macro_dir / "Module1.xba").write_text(_RECALC_MACRO, encoding="utf-8")

        cmd = [
            soffice_path, "--headless", "--norestore",
            f"-env:UserInstallation={profile_url}",
            "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application",
            abs_path,
        ]
        try:
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        except subprocess.TimeoutExpired:
            print(f"  ⚠ {timeout}с дотор дуусаагүй — дахин ажиллуулж үзнэ үү")
            return False

        if result.returncode != 0:
            print(f"  ⚠ LibreOffice алдаатай гарлаа: {(result.stderr or '')[:300]}")
            return False
        print("  ✓ Бүх томьёо дахин тооцоологдож, файл хадгалагдлаа")
        return True


# ── 4b. Доод урсгалын (downstream) хуудсуудыг шинэчлэх ─────────────────
# Анхаар: "Өмчлөл ба гүйцэтгэл" нь түүхэн тогтмол судалгаа (2025/03–2026/06) тул
# SNAPSHOT_SHEETS-д ОРУУЛАХГҮЙ (эс бөгөөс сүүлийн багана гулсаж эвдэрнэ).
SNAPSHOT_SHEETS = [
    "Дашборд", "Харьцуулалт (9 банк)", "Активын чанар", "CAMELS дүгнэлт",
    "Graham Number", "Гүйцэх — ногдол ашиг",
]

TREND_BLOCKS = {
    "9 банк зэрэгцүүлэлт": [(6, "bal", 22), (17, "bal", 8), (28, "bal", 27), (39, "bal", 40)],
    "Ашгийн зэрэгцүүлэлт":  [(6, "inc", 13), (18, "inc", 5), (29, "inc", 7)],
    "9 банк ашиг":          [(6, "inc", 13)],
    "Хүүгийн маржин":       [(6, "inc", 7), (18, "inc", None)],
}
BANK_TREND_OFFSET = {"Төрийн банк": 0, "ХасБанк": 1, "ХХБ": 2, "Голомт": 3, "Хаан банк": 4}

RATIO_SHEET = "Зохистой харьцаа"
RATIO_BLOCKS = [
    (5, "нэгдүгээр зэрэглэлийн өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын зохистой харьцаа"),
    (17, "өөрийн хөрөнгө болон эрсдэлээр жигнэсэн активын харьцаа"),
    (29, "төлбөр түргэн гүйцэтгэх чадварын үзүүлэлт"),
    (41, "гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа (нэгж валютаар)"),
    (53, "гадаад валютын нээлттэй позици болон өөрийн хөрөнгийн харьцаа (нийт)"),
]


def normalize_ratio_label(s: str) -> str:
    s = re.sub(r"\[.*?\]", "", str(s))
    return re.sub(r"\s+", " ", s).strip().lower()


def update_ratio_sheet(wb, bank: str, date_label: str, raw_labels: dict[str, float | None]) -> int:
    """Зохистой харьцааны 5 блокт тухайн банкны мөрөнд шинэ (эсвэл байгаа)
    багана дээр утга бичнэ."""
    if RATIO_SHEET not in wb.sheetnames:
        return 0
    offset = BANK_TREND_OFFSET.get(bank)
    if offset is None:
        return 0
    ws = wb[RATIO_SHEET]
    trend_label = trend_date_label(date_label)

    target_col = None
    for c in range(2, ws.max_column + 1):
        if any(str(ws.cell(hr, c).value).strip() == trend_label for hr, _ in RATIO_BLOCKS):
            target_col = c
            break
    if target_col is None:
        target_col = ws.max_column + 1

    norm_raw = {normalize_ratio_label(k): v for k, v in raw_labels.items() if v is not None}

    changed = 0
    for header_row, block_label_norm in RATIO_BLOCKS:
        val = norm_raw.get(block_label_norm)
        if val is None:
            for k, v in norm_raw.items():
                if block_label_norm in k or k in block_label_norm:
                    val = v
                    break
        if val is None:
            block_words = set(block_label_norm.split())
            best_v, best_score = None, (0.0, 0)
            for k, v in norm_raw.items():
                k_words = set(k.split())
                if not k_words:
                    continue
                overlap = len(block_words & k_words) / len(block_words)
                score = (overlap, -len(k_words))
                if overlap >= 0.6 and score > best_score:
                    best_v, best_score = v, score
            val = best_v
        ws.cell(header_row, target_col, value=trend_label)
        if val is None:
            continue

        decimal_val = val / 100.0 if abs(val) > 1.5 else val
        r = header_row + 1 + offset
        cell = ws.cell(r, target_col, value=decimal_val)
        copy_cell_style(ws.cell(r, target_col - 1), cell)
        changed += 1
    return changed


def fix_khasbank_cumulative_to_standalone(ws, header_row: int, new_col: int, date_label: str = "") -> int:
    """ХасБанкны орлогын хуримтлалаас тухайн улирлын дан дүнг гаргана."""
    year = str(date_label)[:4]
    prior_cols = []
    for c in range(2, new_col):
        h = str(ws.cell(header_row, c).value or "").strip()
        if year and h.startswith(year):
            prior_cols.append(c)
    if not prior_cols:
        return 0
    fixed = 0
    for r in range(header_row + 1, ws.max_row + 1):
        new_val = ws.cell(r, new_col).value
        if not isinstance(new_val, (int, float)):
            continue
        prior = [ws.cell(r, c).value for c in prior_cols]
        if not all(isinstance(p, (int, float)) for p in prior):
            continue
        ws.cell(r, new_col, value=new_val - sum(prior))
        fixed += 1
    return fixed


ANNUALIZE_SHEETS = ["Дашборд", "Харьцуулалт (9 банк)", "CAMELS дүгнэлт", "Гүйцэх — ногдол ашиг"]
ANNUAL_FACTOR = {1: "4", 2: "2", 3: "(4/3)", 4: "1"}
_ANN_RE = re.compile(r"\*\s*(?:\(4/3\)|[124])(?![\d.])")


def update_annualization(wb, bank: str, quarter: int) -> int:
    """Бүх 9 банкны (МХБ 5 + бусад 4) ROE/ROA жилчлэлийн коэффициентийг
    (Q1×4, Q2×2, Q3×4/3, Q4×1) бүх хуудсанд — түүний дотор 'Харьцуулалт (9 банк)'
    хуудасны B–J (2..10) багануудад — автоматаар шинэчилнэ."""
    factor = ANNUAL_FACTOR[quarter]
    changed = 0
    for sheet in ANNUALIZE_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if not (isinstance(v, str) and v.startswith("=") and _ANN_RE.search(v)):
                    continue
                names = [b for b in ALL_BANKS if f"'{b} " in v]
                if names:
                    owner = names[0]
                elif sheet == "Харьцуулалт (9 банк)" and 2 <= cell.column <= 1 + len(ALL_BANKS):
                    owner = ALL_BANKS[cell.column - 2]
                else:
                    continue
                if owner != bank:
                    continue
                new_v = _ANN_RE.sub(f"*{factor}", v)
                if new_v != v:
                    cell.value = new_v
                    changed += 1
    return changed


# Анхаар: "Graham Number" нь 4 улирлын TTM ашиг тул YTD_SHEETS-ээс хассан
# (rebuild_ttm_formulas тусад нь шинэчилнэ).
YTD_SHEETS = ["Дашборд", "Харьцуулалт (9 банк)", "CAMELS дүгнэлт", "Гүйцэх — ногдол ашиг"]
_KHAS_YTD_RE = re.compile(r"'ХасБанк орлого'![A-Z]+13(?:\+'ХасБанк орлого'![A-Z]+13)*")


def rebuild_khasbank_ytd(wb, date_label: str) -> int:
    """ХасБанкны YTD (оны Q1..Qn дан ашгийн нийлбэр) томьёог дахин барина."""
    if "ХасБанк орлого" not in wb.sheetnames:
        return 0
    ws_inc = wb["ХасБанк орлого"]
    hdr = HEADER_ROW["ХасБанк"]["inc"]
    year = str(date_label).replace("*", "").strip()[:4]
    _, last_col = get_excel_last_date(ws_inc, hdr)
    letters = [col_letter(c) for c in range(2, last_col + 1)
               if str(ws_inc.cell(hdr, c).value or "").strip().startswith(year)]
    if not letters:
        return 0
    chain = "+".join(f"'ХасБанк орлого'!{L}13" for L in letters)
    changed = 0
    for sheet in YTD_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        for row in wb[sheet].iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("=") and _KHAS_YTD_RE.search(v):
                    new_v = _KHAS_YTD_RE.sub(chain, v)
                    if new_v != v:
                        cell.value = new_v
                        changed += 1
    return changed


def _parse_period_tuple(date_label: str) -> tuple[int, int] | None:
    d = str(date_label or "").replace("*", "").strip()
    m = re.match(r"^(20\d\d)/(\d{2})/(\d{2})$", d)
    if not m:
        return None
    y, mth = int(m.group(1)), int(m.group(2))
    if mth not in (3, 6, 9, 12):
        return None
    return y, mth // 3


def _build_ttm_profit_formula(wb, bank: str, date_label: str) -> str | None:
    """Тухайн банкны сүүлийн 4 улирлын (TTM) цэвэр ашгийн Excel томьёог
    улирлаас (Q1–Q4) хамааруулан зөв үүсгэнэ:
      • ХасБанк (дан дүн): сүүлийн 4 улирлын нийлбэр (Q-3 + Q-2 + Q-1 + Q)
      • Хуримтлалын банкууд:
          - Q4 (FY): ='<банк> орлого'!<cur><row>
          - Q1–Q3:   ='<банк> орлого'!<cur><row>+'<банк> орлого'!<prevFY><row>-'<банк> орлого'!<prevSameQ><row>
    """
    inc_sh = f"{bank} орлого"
    if inc_sh not in wb.sheetnames:
        return None
    ws_inc = wb[inc_sh]
    hdr = HEADER_ROW.get(bank, {}).get("inc", 4)
    p = _parse_period_tuple(date_label)
    if not p:
        return None
    y, q = p

    # Цэвэр ашгийн мөр (ХХБ: 14, бусад: 13; нэрээр давхар баталгаажуулна)
    profit_row = 14 if bank == "ХХБ" else 13
    for r in range(hdr + 1, ws_inc.max_row + 1):
        lab = normalize_row_label(ws_inc.cell(r, 1).value or "")
        if bank == "ХХБ" and lab == "тайлант үеийн цэвэр ашиг":
            profit_row = r
            break
        if bank != "ХХБ" and lab in ("татварын дараах ашиг", "татварын дараах ашиг алдагдал"):
            profit_row = r
            break

    # (он, улирал) -> баганын үсэг
    col_by_p: dict[tuple[int, int], str] = {}
    for c in range(2, ws_inc.max_column + 1):
        pp = _parse_period_tuple(ws_inc.cell(hdr, c).value)
        if pp:
            col_by_p[pp] = col_letter(c)

    cur_l = col_by_p.get((y, q))
    if not cur_l:
        return None

    if bank == "ХасБанк":
        # Сүүлийн 4 улирлыг цуглуулах (жиш. 2026Q4 -> 26Q1..26Q4; 2027Q1 -> 26Q2..27Q1)
        seq = []
        cy, cq = y, q
        for _ in range(4):
            seq.append((cy, cq))
            cq -= 1
            if cq == 0:
                cq = 4
                cy -= 1
        seq.reverse()
        if all(sp in col_by_p for sp in seq):
            return "=" + "+".join(f"'{inc_sh}'!{col_by_p[sp]}{profit_row}" for sp in seq)
        # 4 улирал хүрэхгүй бол байгаа оны YTD-г жилчилнэ
        same_yr = [col_by_p[(y, qq)] for qq in range(1, q + 1) if (y, qq) in col_by_p]
        if same_yr:
            f = ANNUAL_FACTOR[q]
            inner = "+".join(f"'{inc_sh}'!{L}{profit_row}" for L in same_yr)
            return f"=({inner})*{f}" if f != "1" else f"={inner}"
        return None

    # Хуримтлалын банкууд
    if q == 4:
        return f"='{inc_sh}'!{cur_l}{profit_row}"
    prev_fy = col_by_p.get((y - 1, 4))
    prev_sq = col_by_p.get((y - 1, q))
    if prev_fy and prev_sq:
        return f"='{inc_sh}'!{cur_l}{profit_row}+'{inc_sh}'!{prev_fy}{profit_row}-'{inc_sh}'!{prev_sq}{profit_row}"
    f = ANNUAL_FACTOR[q]
    return f"='{inc_sh}'!{cur_l}{profit_row}*{f}" if f != "1" else f"='{inc_sh}'!{cur_l}{profit_row}"


def rebuild_ttm_formulas(wb, bank: str, date_label: str) -> int:
    """Graham Number (B5:B9) болон Төрийн банк ногдол ашиг (B5, B6, гарчиг)
    хуудсуудын TTM ашгийн томьёог одоогийн улиралд яг тааруулан дахин барина."""
    ttm_f = _build_ttm_profit_formula(wb, bank, date_label)
    if not ttm_f:
        return 0
    changed = 0
    clean_d = str(date_label).replace("*", "").strip()

    # 1. Graham Number (МХБ-ийн 5 банк)
    if "Graham Number" in wb.sheetnames and bank in BANKS:
        ws_g = wb["Graham Number"]
        for r in range(5, min(ws_g.max_row + 1, 12)):
            if str(ws_g.cell(r, 1).value or "").strip() == bank:
                if ws_g.cell(r, 2).value != ttm_f:
                    ws_g.cell(r, 2).value = ttm_f
                    changed += 1
                break

    # 2. Төрийн банк ногдол ашиг
    if bank == "Төрийн банк" and "Төрийн банк ногдол ашиг" in wb.sheetnames:
        ws_sd = wb["Төрийн банк ногдол ашиг"]
        _, last_b = get_excel_last_date(wb["Төрийн банк баланс"], HEADER_ROW["Төрийн банк"]["bal"])
        eq_f = f"='Төрийн банк баланс'!{col_letter(last_b)}40"
        if ws_sd["B5"].value != eq_f:
            ws_sd["B5"].value = eq_f
            changed += 1
        if ws_sd["B6"].value != ttm_f:
            ws_sd["B6"].value = ttm_f
            changed += 1
        for coord in ("A5", "A6", "A55"):
            v = ws_sd[coord].value
            if isinstance(v, str):
                nv = re.sub(r"20\d\d/\d\d/\d\d", clean_d, v)
                if nv != v:
                    ws_sd[coord].value = nv
                    changed += 1

    return changed


def update_statebank_detail_sheets(wb, date_label: str,
                                   old_col_bal: int, new_col_bal: int,
                                   old_col_inc: int, new_col_inc: int) -> int:
    """Төрийн банкны шинэ улирал ороход 'Төрийн банк харьцаа' болон
    'Төрийн банк динамик' (Б, В бүтэц) хуудсуудыг автоматаар шинэчилнэ."""
    changed = 0
    p = _parse_period_tuple(date_label)
    if not p:
        return 0
    _, q = p
    clean_d = str(date_label).replace("*", "").strip()
    t_lbl = trend_date_label(date_label)
    ob, nb = col_letter(old_col_bal), col_letter(new_col_bal)
    oi, ni = col_letter(old_col_inc), col_letter(new_col_inc)
    factor = ANNUAL_FACTOR[q]

    # 1. Төрийн банк харьцаа: шинэ улирлын багана нэмэх (эсвэл байгааг шинэчлэх)
    if "Төрийн банк харьцаа" in wb.sheetnames:
        ws = wb["Төрийн банк харьцаа"]
        target_col = None
        for c in range(2, ws.max_column + 1):
            if str(ws.cell(3, c).value or "").strip() == t_lbl:
                target_col = c
                break
        if target_col is None:
            # Сүүлийн хоосон биш томьёотой баганыг олно
            last_c = max(
                (c for c in range(2, ws.max_column + 1)
                 if isinstance(ws.cell(5, c).value, str) and ws.cell(5, c).value.startswith("=")),
                default=1,
            )
            target_col = last_c + 1
        src_col = target_col - 1
        if src_col >= 2:
            h_cell = ws.cell(3, target_col, value=t_lbl)
            copy_cell_style(ws.cell(3, src_col), h_cell)
            src_let, tgt_let = col_letter(src_col), col_letter(target_col)
            if src_let in ws.column_dimensions and ws.column_dimensions[src_let].width:
                ws.column_dimensions[tgt_let].width = ws.column_dimensions[src_let].width
            for r in range(4, ws.max_row + 1):
                sv = ws.cell(r, src_col).value
                if isinstance(sv, str) and sv.startswith("="):
                    nv = re.sub(rf"('Төрийн банк баланс'!){ob}(\d+)", rf"\g<1>{nb}\2", sv)
                    nv = re.sub(rf"('Төрийн банк орлого'!){oi}(\d+)", rf"\g<1>{ni}\2", nv)
                    if r in (22, 23, 24) and _ANN_RE.search(nv):
                        nv = _ANN_RE.sub(f"*{factor}", nv)
                    if nv != sv or ws.cell(r, target_col).value != nv:
                        cell = ws.cell(r, target_col, value=nv)
                        copy_cell_style(ws.cell(r, src_col), cell)
                        changed += 1

    # 2. Төрийн банк динамик: Б (Хөрөнгийн бүтэц) ба В (Эх үүсвэрийн бүтэц)
    if "Төрийн банк динамик" in wb.sheetnames:
        ws = wb["Төрийн банк динамик"]
        for coord in ("A15", "A25"):
            v = ws[coord].value
            if isinstance(v, str):
                nv = re.sub(r"20\d\d/\d\d/\d\d", clean_d, v)
                if nv != v:
                    ws[coord].value = nv
                    changed += 1
        pat_bal = re.compile(rf"('Төрийн банк баланс'!){ob}(\d+)")
        for r in range(16, ws.max_row + 1):
            for c in (2, 3):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.startswith("="):
                    nv = pat_bal.sub(rf"\g<1>{nb}\2", v)
                    if nv != v:
                        ws.cell(r, c).value = nv
                        changed += 1

    return changed


PERIOD_LABEL_CELLS = {
    "Тайлбар": ["B5"],
    "Дашборд": ["A2", "A4", "A8", "A14"],
    "Харьцуулалт (9 банк)": ["A2", "A4", "A11", "A12", "A18"],
    "Активын чанар": ["A2", "A4"],
    "Graham Number": ["A2"],
    "CAMELS дүгнэлт": ["A8"],
    "Гүйцэх — ногдол ашиг": ["A4"],
}
_PERIOD_NAME = {1: "3 сар", 2: "H1", 3: "9 сар", 4: "FY"}
NON_MSE_BANKS = "Капитрон, Ариг, Богд, Транс банк"


def update_period_labels(wb, old_date: str, new_date: str, all_five_updated: bool = True) -> int:
    """Дашборд, Харьцуулалт, Активын чанар, Graham Number, CAMELS, Гүйцэх,
    Тайлбар хуудсуудын гарчгийн огноог шинэчилнэ."""
    if not all_five_updated:
        print("  ⚠ 5 банк бүгд шинэчлэгдээгүй тул гарчгийн огноог гараар шинэчилнэ үү")
        return 0
    old_d, new_d = old_date.replace("*", ""), new_date.replace("*", "")
    year, month = new_d[:4], int(new_d[5:7])
    quarter = month // 3
    pname = _PERIOD_NAME[quarter]
    period = f"{year} {pname}" if quarter < 4 else f"FY{year}"
    changed = 0
    for sheet, cells in PERIOD_LABEL_CELLS.items():
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for coord in cells:
            v = ws[coord].value
            if not isinstance(v, str) or v.startswith("="):
                continue
            s = v.replace(old_d, new_d)
            s = re.sub(r"Цэвэр ашиг (?:FY\d{4}|\d{4} (?:3 сар|H1|9 сар))(?: \(YTD\))?",
                       f"Цэвэр ашиг {period} (YTD)", s)
            s = re.sub(r"Цэвэр ашиг \((?:\d{4} (?:3 сар|H1|9 сар)|FY\d{4})\)", f"Цэвэр ашиг ({period})", s)
            s = re.sub(r"Бүх 9 банк( —)? ?(" + re.escape(new_d) + r")",
                       lambda m: f"МХБ-ийн 5 банк{m.group(1) or ''} {m.group(2)}; {NON_MSE_BANKS} — {old_d}", s)
            if s != v:
                ws[coord].value = s
                changed += 1
    return changed


def col_letter(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def repoint_snapshot_formulas(wb, bank: str, old_col_bal: int, new_col_bal: int,
                              old_col_inc: int, new_col_inc: int) -> int:
    """SNAPSHOT_SHEETS доторх тухайн банкны баланс/орлого томьёог шинэ багана руу
    шилжүүлнэ. Мөн Graham Number TTM томьёо болон Төрийн банкны дэлгэрэнгүй
    хуудсуудыг (харьцаа, ногдол ашиг, динамик) зэрэг шинэчилнэ."""
    old_b, new_b = col_letter(old_col_bal), col_letter(new_col_bal)
    old_i, new_i = col_letter(old_col_inc), col_letter(new_col_inc)
    pat_bal = re.compile(rf"('{re.escape(bank)} баланс'!){old_b}(\d+)")
    pat_inc = re.compile(rf"('{re.escape(bank)} орлого'!){old_i}(\d+)")
    changed = 0
    for sheet in SNAPSHOT_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                # Graham Number B багана нь TTM ашиг тул доор rebuild_ttm_formulas шинэчилнэ
                if sheet == "Graham Number" and cell.column == 2:
                    continue
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    new_val = pat_bal.sub(rf"\g<1>{new_b}\2", cell.value)
                    new_val = pat_inc.sub(rf"\g<1>{new_i}\2", new_val)
                    if new_val != cell.value:
                        cell.value = new_val
                        changed += 1

    bal_sh = f"{bank} баланс"
    if bal_sh in wb.sheetnames:
        hdr_b = HEADER_ROW.get(bank, {}).get("bal", 4)
        date_label = str(wb[bal_sh].cell(hdr_b, new_col_bal).value or "").strip()
        if date_label:
            changed += rebuild_ttm_formulas(wb, bank, date_label)
            if bank == "Төрийн банк":
                changed += update_statebank_detail_sheets(
                    wb, date_label, old_col_bal, new_col_bal, old_col_inc, new_col_inc
                )
    return changed


def trend_date_label(date_label: str) -> str:
    """Эх sheet-ийн 'YYYY/MM/DD[*]' огноог trend хуудасны 'YYYY/MM' форматад хөрвүүлнэ."""
    return date_label.replace("*", "")[:7]


def add_trend_columns(wb, bank: str, date_label: str,
                      old_col_bal: int, new_col_bal: int,
                      old_col_inc: int, new_col_inc: int) -> int:
    """TREND_BLOCKS хуудсуудад 9 банкны аль ч мөрөнд шинэ улирлын багана нэмнэ.
    Банкийг A баганын нэрээр олж, блок бүрийн 'Банк / Улирал' толгой болон
    баганын өргөнийг бүрэн бөглөнө."""
    label = trend_date_label(date_label)
    ob, nb = col_letter(old_col_bal), col_letter(new_col_bal)
    oi, ni = col_letter(old_col_inc), col_letter(new_col_inc)
    pat_bal = re.compile(rf"('{re.escape(bank)} баланс'!){ob}(\d+)")
    pat_inc = re.compile(rf"('{re.escape(bank)} орлого'!){oi}(\d+)")
    changed = 0
    for sheet in TREND_BLOCKS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hdr_rows = [
            r for r in range(1, ws.max_row + 1)
            if str(ws.cell(r, 1).value or "").strip().lower().startswith("банк / улирал")
        ]
        if not hdr_rows:
            continue

        target_col = None
        for c in range(2, ws.max_column + 1):
            if any(str(ws.cell(h, c).value or "").strip() == label for h in hdr_rows):
                target_col = c
                break
        if target_col is None:
            last_hdr_col = max(
                (c for c in range(2, ws.max_column + 1)
                 if any(ws.cell(h, c).value not in (None, "") for h in hdr_rows)),
                default=1,
            )
            target_col = last_hdr_col + 1

        prev_let, tgt_let = col_letter(target_col - 1), col_letter(target_col)
        if prev_let in ws.column_dimensions and ws.column_dimensions[prev_let].width:
            ws.column_dimensions[tgt_let].width = ws.column_dimensions[prev_let].width

        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 1).value or "").strip() != bank:
                continue
            src_c = next(
                (c for c in range(target_col - 1, 1, -1)
                 if isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.startswith("=")),
                None,
            )
            if src_c is None:
                continue
            f = ws.cell(r, src_c).value
            f2 = pat_bal.sub(rf"\g<1>{nb}\2", f)
            f2 = pat_inc.sub(rf"\g<1>{ni}\2", f2)
            if f2 == f:
                continue
            cell = ws.cell(r, target_col, value=f2)
            copy_cell_style(ws.cell(r, src_c), cell)
            changed += 1

        for h in hdr_rows:
            if ws.cell(h, target_col).value in (None, ""):
                h_cell = ws.cell(h, target_col, value=label)
                copy_cell_style(ws.cell(h, target_col - 1), h_cell)
    return changed


# ── 5. Telegram мэдэгдэл ────────────────────────────────────────────────
def send_telegram_message(text: str) -> bool:
    tok = os.environ.get("TELEGRAM_BOT_TOKEN") or TELEGRAM_BOT_TOKEN
    chat = os.environ.get("TELEGRAM_CHAT_ID") or TELEGRAM_CHAT_ID
    if not tok or not chat:
        print("  ℹ TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID тохируулаагүй тул Telegram алгасав")
        print("  --- Мэдэгдлийн агуулга ---")
        print(text)
        return False
    url = f"https://api.telegram.org/bot{tok}/sendMessage"
    try:
        resp = requests.post(url, data={"chat_id": chat, "text": text, "parse_mode": "HTML"}, timeout=15)
        resp.raise_for_status()
        try:
            body = resp.json()
            if isinstance(body, dict) and body.get("ok") is False:
                print(f"  ⚠ Telegram API алдаа: {body}")
                return False
        except ValueError:
            pass
        print("  ✓ Telegram мэдэгдэл илгээгдлээ")
        return True
    except Exception as e:
        print(f"  ⚠ Telegram илгээхэд алдаа гарлаа: {e}")
        return False


# ── 6. Үндсэн урсгал ─────────────────────────────────────────────────────
def resolve_excel_path() -> str | None:
    """CLI болон Jupyter/Colab орчинд .xlsx файлын замыг найдвартай олно."""
    for a in sys.argv[1:]:
        if a.lower().endswith(".xlsx") and Path(a).exists():
            return a
    xlsx_files = [p for p in Path(".").glob("*.xlsx") if not p.name.startswith("~$")]
    if len(xlsx_files) == 1:
        print(f"ℹ Excel файлын зам аргументаар өгөгдөөгүй тул автоматаар олдсон: {xlsx_files[0]}")
        return str(xlsx_files[0])
    if len(xlsx_files) > 1:
        print("❌ Одоогийн хавтаст хэд хэдэн .xlsx файл байна, аль нэгийг нь тодорхой зааж өгнө үү:")
        for p in xlsx_files:
            print(f"   - {p}")
    return None


def main():
    check_only = "--check" in sys.argv
    excel_path = resolve_excel_path()

    if excel_path is None:
        print("Ашиглах:")
        print("  Терминалаас:  python3 bank_financials_bot.py <excel_file.xlsx> [--check]")
        print("  Colab/Jupyter-ээс:")
        print('    !python3 bank_financials_bot.py "docs/Есөн_банк_шинжилгээ.xlsx"')
        sys.exit(1)

    if not Path(excel_path).exists():
        print(f"❌ {excel_path} олдсонгүй")
        sys.exit(1)

    wb = load_workbook(excel_path)
    telegram_lines = [f"📊 <b>Банкны санхүүгийн тайлангийн шалгалт</b> — {datetime.now().strftime('%Y-%m-%d %H:%M')}"]
    any_updated = False
    updated_banks: dict = {}

    for bank, info in BANKS.items():
        print(f"\n{'='*60}\n🔍 {bank} ({info['ticker']}, id={info['id']})")

        site_raw = None
        if bank == "Голомт" and "--golomt-site" in sys.argv:
            try:
                site = fetch_golomt_site()
            except Exception as e:
                site = None
                print(f"  ⚠ Голомтын сайтаас татахад алдаа: {e}")
            if not site:
                telegram_lines.append(f"⚠️ {bank}: сайтаас тайлан олдсонгүй")
                continue
            api_date, site_raw = site
            print(f"  Голомтын сайт дээрх сүүлийн тайлан: {api_date} ({len(site_raw)} шошго)")
        else:
            try:
                quarter_info = fetch_quarter_info(info["id"])
            except Exception as e:
                print(f"  ⚠ Улирал тодорхойлоход алдаа гарлаа: {e}")
                telegram_lines.append(f"⚠️ {bank}: улирал тодорхойлоход алдаа ({e})")
                continue

            if not quarter_info:
                print("  ⚠ Улирлын мэдээлэл олдсонгүй (хуудасны бүтэц өөрчлөгдсөн байж болзошгүй)")
                telegram_lines.append(f"⚠️ {bank}: улирал тодорхойлогдсонгүй")
                continue

            api_date = quarter_end_date(quarter_info["year"], quarter_info["quarter"])
            print(f"  MSE дээрх сүүлийн тайлан: {quarter_info['heading']} -> {api_date}")

        ws_bal = wb[f"{bank} баланс"]
        ws_inc = wb[f"{bank} орлого"]
        hdr_bal = HEADER_ROW[bank]["bal"]
        hdr_inc = HEADER_ROW[bank]["inc"]
        excel_date_bal, last_col_bal = get_excel_last_date(ws_bal, hdr_bal)
        excel_date_inc, last_col_inc = get_excel_last_date(ws_inc, hdr_inc)
        print(f"  Excel дэх сүүлийн огноо: {excel_date_bal}")

        if api_date.replace("*", "") <= excel_date_bal.replace("*", ""):
            print("  ✓ Аль хэдийн сүүлийн үеийн мэдээлэлтэй байна, алгасав")
            telegram_lines.append(f"✓ {bank}: {excel_date_bal} (шинэчлэл шаардлагагүй)")
            continue

        print(f"  🌟 ШИНЭ тайлан олдлоо: {excel_date_bal} -> {api_date}")

        if site_raw is not None:
            report = {"raw_labels": site_raw, "source": GOLOMT_SITE_URL}
        else:
            try:
                report = fetch_full_report(info["id"])
            except Exception as e:
                report = None
                print(f"  ⚠ Тайлан файл татахад алдаа гарлаа: {e}")

        if not report or not report.get("raw_labels"):
            print("  ❌ Албан ёсны тайлан файл олдсонгүй эсвэл задлагдсангүй — алгасав")
            telegram_lines.append(f"❌ {bank}: {excel_date_bal} → {api_date} — тайлан файл олдсонгүй")
            continue

        raw_labels = report["raw_labels"]
        print(f"  ✓ Тайлан файлаас {len(raw_labels)} шошго задлагдлаа (эх: {report['source']})")

        if check_only:
            telegram_lines.append(f"🆕 {bank}: {excel_date_bal} -> {api_date} (--check горим, бичихгүй)")
            continue

        any_updated = True
        new_col_bal = last_col_bal + 1
        new_col_inc = last_col_inc + 1
        written_bal, empty_bal = write_new_quarter_full(ws_bal, hdr_bal, new_col_bal, api_date, raw_labels)
        written_inc, empty_inc = write_new_quarter_full(
            ws_inc, hdr_inc, new_col_inc, api_date, raw_labels,
            cumulative_flow=(bank == "ХасБанк"),
        )

        if bank == "ХасБанк":
            n_fixed = fix_khasbank_cumulative_to_standalone(ws_inc, hdr_inc, new_col_inc, api_date)
            print(f"  ✓ ХасБанк орлого: {n_fixed} мөрийг хуримтлалаас дан дүн рүү хөрвүүлэв")

        print(f"  ✓ Баланс: {len(written_bal)} мөр | Орлого: {len(written_inc)} мөр бичигдлээ")
        if empty_bal or empty_inc:
            print(f"  ⚠ Хоосон үлдсэн мөрүүд: баланс={empty_bal[:5]}, орлого={empty_inc[:5]}")

        n_repointed = repoint_snapshot_formulas(wb, bank, last_col_bal, new_col_bal, last_col_inc, new_col_inc)
        if bank == "ХасБанк":
            n_ytd = rebuild_khasbank_ytd(wb, api_date)
            print(f"  ✓ ХасБанк YTD ашгийн нийлбэр: {n_ytd} томьёо дахин баригдлаа")
        updated_banks[bank] = (excel_date_bal, api_date)
        n_ann = update_annualization(wb, bank, int(api_date[5:7]) // 3)
        print(f"  ✓ Жилчлэлийн коэффициент: {n_ann} томьёо шинэчлэгдлээ")
        n_trend = add_trend_columns(wb, bank, api_date, last_col_bal, new_col_bal, last_col_inc, new_col_inc)
        n_ratio = update_ratio_sheet(wb, bank, api_date, raw_labels) if UPDATE_RATIO_SHEET else 0
        print(f"  ✓ Доод урсгал: {n_repointed} snapshot/TTM нүд; {n_trend} trend нүд"
              + (f"; Зохистой харьцаа {n_ratio}/5" if UPDATE_RATIO_SHEET else ""))

        empty_summary = ""
        if empty_bal or empty_inc:
            all_empty = (empty_bal + empty_inc)[:8]
            empty_summary = f"\n   ⚠️ Тохирол олдоогүй ({len(empty_bal)+len(empty_inc)} мөр): {', '.join(all_empty)}{'...' if len(empty_bal)+len(empty_inc) > 8 else ''}"
        telegram_lines.append(
            f"🆕 <b>{bank}</b>: {excel_date_bal} → <b>{api_date}</b>\n"
            f"   Баланс: {len(written_bal)} мөр, Орлого: {len(written_inc)} мөр амжилттай бичигдлээ."
            f"{empty_summary}"
        )

    if check_only:
        print("\n--check горим тул хадгалаагүй.")
        send_telegram_message("\n\n".join(telegram_lines))
        return

    if any_updated:
        olds = {o for o, _ in updated_banks.values()}
        news = {n for _, n in updated_banks.values()}
        if len(olds) == 1 and len(news) == 1:
            n_lbl = update_period_labels(wb, next(iter(olds)), next(iter(news)),
                                         all_five_updated=len(updated_banks) == len(BANKS))
            print(f"  ✓ Гарчгийн огноо: {n_lbl} нүд шинэчлэгдлээ")
        wb.save(excel_path)
        print(f"\n✓ {excel_path} хадгалагдлаа")
        print("\n🔄 Дахин тооцоолж байна...")
        recalc_workbook(excel_path)
    else:
        print("\nℹ Ямар ч банкинд шинэ тайлан олдсонгүй — файл өөрчлөгдөөгүй")

    wb.close()
    send_telegram_message("\n\n".join(telegram_lines))


if __name__ == "__main__":
    main()
