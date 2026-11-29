#!/usr/bin/env python3
"""
fetch_prices.py — 5 банкны (SBM, XAC, TDB, GLMT, KHAN) арилжааны түүхийг
open.mse.mn/securities/{ID}/tab/tradeinfo-оос татаж, OHLC хязгаарыг хэвийнжүүлж,
data/price_data.json-той нэгтгэнэ.

Компанийн ID (open.mse.mn/securities/{ID}):
    564 = Төрийн банк (SBM)
    568 = ХасБанк (XAC)
    567 = ХХБ (TDB)
    562 = Голомт (GLMT)
    563 = Хаан банк (KHAN)

Ажиллуулах:
    pip install -r requirements.txt
    python3 scripts/fetch_prices.py            # бүрэн түүхийг татаж нэгтгэнэ
    python3 scripts/fetch_prices.py --check    # татахгүй, одоогийн байдал ба OHLC чанар шалгана
    python3 scripts/fetch_prices.py --sanitize # сүлжээгүй, price_data.json-ийн OHLC гажгийг цэвэрлэнэ
"""
from __future__ import annotations

import json
import os
import re
import sys
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://open.mse.mn"
REPO_ROOT = Path(__file__).resolve().parent.parent
DATA_FILE = REPO_ROOT / "data" / "price_data.json"

BANKS = {
    "Төрийн банк": {"ticker": "SBM", "id": 564},
    "ХасБанк":     {"ticker": "XAC", "id": 568},
    "ХХБ":         {"ticker": "TDB", "id": 567},
    "Голомт":      {"ticker": "GLMT", "id": 562},
    "Хаан банк":   {"ticker": "KHAN", "id": 563},
}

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

DATE_RE = re.compile(r"^(20\d\d)[./-](\d{2})[./-](\d{2})")


def build_session() -> requests.Session:
    """Timeout / 429 / 5xx алдаанд автоматаар 3 удаа давтан оролддог HTTP сешн."""
    s = requests.Session()
    retries = Retry(
        total=3,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST"],
    )
    s.mount("https://", HTTPAdapter(max_retries=retries))
    s.mount("http://", HTTPAdapter(max_retries=retries))
    s.headers.update(HEADERS)
    return s


SESSION = build_session()


def _request(method: str, url: str, headers: dict | None = None, timeout: int = 30, **kwargs) -> requests.Response:
    """SSL баталгаажуулалттай хүсэлт; зөвхөн SSLError гарвал verify=False нөөц ашиглана."""
    fn = getattr(SESSION, method)
    try:
        return fn(url, headers=headers, timeout=timeout, **kwargs)
    except requests.exceptions.SSLError:
        print(f"  ⚠ SSL гэрчилгээний гинж дутуу — баталгаажуулалтгүйгээр дахин оролдож байна: {url}")
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        kw = dict(kwargs)
        kw["verify"] = False
        return fn(url, headers=headers, timeout=timeout, **kw)


def init_session_token(company_id: int) -> str:
    page_url = f"{BASE_URL}/securities/{company_id}"
    r_page = _request(
        "get",
        page_url,
        headers={
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "none",
            "Sec-Fetch-User": "?1",
            "Upgrade-Insecure-Requests": "1",
        },
        timeout=30,
    )
    r_page.raise_for_status()

    r_tok = _request(
        "post",
        f"{BASE_URL}/api/auth/session-token",
        headers={
            "Accept": "*/*",
            "Origin": BASE_URL,
            "Referer": page_url,
            "Sec-Fetch-Dest": "empty",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Site": "same-origin",
        },
        timeout=30,
    )
    if r_tok.status_code >= 400:
        print(
            f"  [DEBUG] session-token алдаа | status={r_tok.status_code} "
            f"content_type={r_tok.headers.get('Content-Type')!r} "
            f"page_cookies={list(SESSION.cookies.keys())}"
        )
        print(f"  [DEBUG] body={r_tok.text[:1000]!r}")
    r_tok.raise_for_status()

    token = ""
    try:
        payload = r_tok.json()
        if isinstance(payload, dict) and payload.get("success") is True and payload.get("token"):
            token = str(payload["token"])
    except ValueError:
        pass

    if not token:
        token = SESSION.cookies.get("mseSessionToken", "")

    if token and "mseSessionToken" not in SESSION.cookies:
        SESSION.cookies.set("mseSessionToken", token, domain="open.mse.mn", path="/")

    if not token:
        print(
            f"  [DEBUG] session-token олдсонгүй | status={r_tok.status_code} "
            f"cookies={list(SESSION.cookies.keys())} body={r_tok.text[:300]!r}"
        )
    return token


def is_session_required(resp: requests.Response) -> bool:
    if resp.status_code != 403:
        return False
    try:
        body = resp.json()
        return isinstance(body, dict) and body.get("status") == "SESSION_REQUIRED"
    except ValueError:
        return False


def _norm_date(raw_date) -> str | None:
    s = str(raw_date or "").strip()
    m = DATE_RE.match(s)
    if not m:
        return None
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"


def normalize_record(rec: dict) -> tuple[dict | None, bool]:
    """Нэг өдрийн OHLCV бичлэгийг шалгаж хэвийнжүүлнэ:
      • date: YYYY-MM-DD, close > 0, volume >= 0
      • open <= 0 бол close-оор, high/low <= 0 бол open/close-оор нөхнө
      • high = max(open, high, low, close), low = min(open, high, low, close)
        (open, close-ийг хөндөхгүй тул өгөөж болон үнэлгээний харьцаа өөрчлөгдөхгүй)
    Буцаах: (цэвэрлэгдсэн бичлэг эсвэл None, засагдсан эсэх)."""
    dt = _norm_date(rec.get("date"))
    if not dt:
        return None, False
    try:
        o = float(rec["open"])
        h = float(rec["high"])
        l = float(rec["low"])
        c = float(rec["close"])
        v = float(rec["volume"])
    except (KeyError, TypeError, ValueError):
        return None, False

    if c <= 0 or (o <= 0 and c <= 0):
        return None, False

    orig = (round(o, 2), round(h, 2), round(l, 2), round(c, 2), int(round(v)))
    if o <= 0:
        o = c
    if h <= 0:
        h = max(o, c)
    if l <= 0:
        l = min(o, c)
    if v < 0:
        v = 0.0

    fixed_h = max(o, h, l, c)
    fixed_l = min(o, h, l, c)
    clean = {
        "date": dt,
        "open": round(o, 2),
        "high": round(fixed_h, 2),
        "low": round(fixed_l, 2),
        "close": round(c, 2),
        "volume": int(round(v)),
    }
    changed = (clean["open"], clean["high"], clean["low"], clean["close"], clean["volume"]) != orig
    return clean, changed


def parse_chart_data(soup: BeautifulSoup) -> list[dict]:
    el = soup.find("div", id="chart-data")
    if not el:
        return []
    raw = el.get("data-trading-histories")
    if not raw:
        return []

    items = json.loads(raw)
    records, seen = [], set()
    for item in items:
        if item.get("MDSubOrderBookType") and item["MDSubOrderBookType"] != "Regular":
            continue
        rec, _ = normalize_record({
            "date": item.get("dates"),
            "open": item.get("OpeningPrice"),
            "high": item.get("HighPrice"),
            "low": item.get("LowPrice"),
            "close": item.get("ClosingPrice"),
            "volume": item.get("Volume"),
        })
        if rec is None or rec["date"] in seen:
            continue
        seen.add(rec["date"])
        records.append(rec)
    return records


def parse_history_table(soup: BeautifulSoup) -> list[dict]:
    table = soup.find("table", id="trading_history_table")
    if not table:
        return []

    records, seen = [], set()
    for tr in table.select("tbody tr.trading-history-row"):
        tds = [td.get_text(strip=True) for td in tr.find_all("td")]
        if len(tds) < 6 or "-" not in tds[4]:
            continue
        try:
            open_ = float(tds[2].replace(",", "").replace(" ", ""))
            close = float(tds[3].replace(",", "").replace(" ", ""))
            low_str, high_str = [p.strip() for p in tds[4].split("-", 1)]
            low = float(low_str.replace(",", "").replace(" ", ""))
            high = float(high_str.replace(",", "").replace(" ", ""))
            vol = float(tds[5].replace(",", "").replace(" ", ""))
        except ValueError:
            continue
        rec, _ = normalize_record({
            "date": tds[1],
            "open": open_,
            "high": high,
            "low": low,
            "close": close,
            "volume": vol,
        })
        if rec is None or rec["date"] in seen:
            continue
        seen.add(rec["date"])
        records.append(rec)
    return records


def fetch_company_history(company_id: int, token: str) -> tuple[list[dict], str]:
    page_url = f"{BASE_URL}/securities/{company_id}"
    tab_url = f"{page_url}/tab/tradeinfo"

    def _get(tok: str) -> requests.Response:
        req_headers = {
            "Accept": "*/*",
            "Referer": page_url,
            "Sec-Fetch-Dest": "empty",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Site": "same-origin",
        }
        if tok:
            req_headers["X-Session-Token"] = tok
        return _request("get", tab_url, headers=req_headers, timeout=30)

    resp = _get(token)
    if is_session_required(resp) or resp.status_code == 401:
        token = init_session_token(company_id)
        resp = _get(token)

    if resp.status_code >= 400:
        print(f"  [DEBUG] tradeinfo алдаа | status={resp.status_code} body={resp.text[:500]!r}")
    resp.raise_for_status()

    soup = BeautifulSoup(resp.text, "html.parser")
    records = parse_chart_data(soup)
    if not records:
        records = parse_history_table(soup)

    if not records:
        print(f"  [DEBUG] status={resp.status_code} url={resp.url} len={len(resp.text)}")
        print(f"  [DEBUG] body_sample={resp.text[:500]!r}")

    records.sort(key=lambda r: r["date"])
    return records, token


def load_existing(path: Path = DATA_FILE) -> dict:
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def save_atomic(price: dict, path: Path = DATA_FILE) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(price, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


def to_columnar(records: list[dict]) -> dict:
    return {
        "date": [r["date"] for r in records],
        "open": [round(r["open"], 2) for r in records],
        "high": [round(r["high"], 2) for r in records],
        "low": [round(r["low"], 2) for r in records],
        "close": [round(r["close"], 2) for r in records],
        "volume": [int(r["volume"]) for r in records],
    }


def from_columnar(col: dict) -> list[dict]:
    n = len(col.get("date", []))
    return [{
        "date": col["date"][i],
        "open": col["open"][i],
        "high": col["high"][i],
        "low": col["low"][i],
        "close": col["close"][i],
        "volume": col["volume"][i],
    } for i in range(n)]


def sanitize_series(records: list[dict]) -> tuple[list[dict], int]:
    """Одоо байгаа цувааны бүх мөрийг OHLC хэвийнжүүлж, давхар огноог цэвэрлэнэ."""
    by_date: dict[str, dict] = {}
    fixed = 0
    for r in records:
        clean, changed = normalize_record(r)
        if clean is None:
            fixed += 1
            continue
        if changed:
            fixed += 1
        if clean["date"] in by_date:
            fixed += 1
        by_date[clean["date"]] = clean
    out = [by_date[d] for d in sorted(by_date)]
    return out, fixed


def merge(old: list[dict], new: list[dict]) -> tuple[list[dict], int, int]:
    """Хуучин цувааг хэвийнжүүлж, шинэ огноонуудыг нэгтгэнэ.
    Буцаах: (нэгтгэсэн жагсаалт, нэмэгдсэн өдрийн тоо, засагдсан OHLC-ийн тоо)."""
    old_clean, fixed_old = sanitize_series(old)
    existing = {r["date"] for r in old_clean}
    added = []
    for r in new:
        clean, _ = normalize_record(r)
        if clean is not None and clean["date"] not in existing:
            existing.add(clean["date"])
            added.append(clean)
    combined = sorted(old_clean + added, key=lambda r: r["date"])
    return combined, len(added), fixed_old


def run_check(path: Path = DATA_FILE):
    price = load_existing(path)
    total_bad = 0
    for bank, info in BANKS.items():
        recs = price.get(bank, {"date": []})
        n = len(recs["date"])
        last_date = recs["date"][-1] if n else "—"
        last_close = recs["close"][-1] if n else "—"
        bad = sum(
            1 for i in range(n)
            if recs["high"][i] < max(recs["open"][i], recs["close"][i], recs["low"][i]) - 1e-9
            or recs["low"][i] > min(recs["open"][i], recs["close"][i], recs["high"][i]) + 1e-9
        )
        total_bad += bad
        tag = f"  ⚠ OHLC гажиг: {bad}" if bad else "  ✓ OHLC OK"
        print(f"  {info['ticker']:5} ({bank:12}): {n:4} өдөр | сүүлийн: {last_date}  хаалт={last_close}{tag}")
    if total_bad:
        print(f"\n⚠ Нийт {total_bad} OHLC гажиг илэрлээ — `python3 scripts/fetch_prices.py --sanitize` ажиллуулна уу.")


def run_sanitize(path: Path = DATA_FILE) -> int:
    price = load_existing(path)
    total_fixed = 0
    for bank in list(price):
        old = from_columnar(price[bank])
        clean, fixed = sanitize_series(old)
        if fixed:
            price[bank] = to_columnar(clean)
            total_fixed += fixed
            print(f"  ✓ {bank}: {fixed} бичлэг хэвийнжүүллээ ({len(clean)} өдөр)")
    if total_fixed:
        save_atomic(price, path)
        print(f"\n✓ {path} цэвэрлэгдэж хадгалагдлаа (нийт {total_fixed} засвар)")
    else:
        print("✓ Бүх OHLC бичлэг цэвэр байна — өөрчлөлтгүй")
    return total_fixed


def run_fetch(path: Path = DATA_FILE):
    price = load_existing(path)
    total_added = 0
    total_fixed = 0
    any_error = False

    first_id = next(iter(BANKS.values()))["id"]
    try:
        token = init_session_token(first_id)
    except Exception as e:
        print(f"⚠ Сешн токен авахад алдаа гарлаа: {e}")
        sys.exit(2)

    for bank, info in BANKS.items():
        print(f"→ {bank} ({info['ticker']}, id={info['id']}) татаж байна...")
        try:
            history, token = fetch_company_history(info["id"], token)
        except Exception as e:
            print(f"  ⚠ Алдаа: {e}")
            any_error = True
            continue
        if not history:
            print("  ⚠ Хоосон хариу ирлээ — хуудасны бүтэц өөрчлөгдсөн байж болзошгүй")
            any_error = True
            continue
        old = from_columnar(price.get(bank, {"date": [], "open": [], "high": [], "low": [], "close": [], "volume": []}))
        combined, added, fixed = merge(old, history)
        price[bank] = to_columnar(combined)
        total_added += added
        total_fixed += fixed
        last = combined[-1]
        fix_note = f", {fixed} OHLC засав" if fixed else ""
        print(f"  {len(old)} → {len(combined)} өдөр (+{added}{fix_note}) | сүүлийн: {last['date']}  хаалт={last['close']}")
        time.sleep(1.5)

    if total_added > 0 or total_fixed > 0 or not path.exists():
        save_atomic(price, path)
        print(f"\n✓ {path} бичигдлээ (нийт +{total_added} шинэ өдөр, {total_fixed} OHLC засвар)")
    else:
        print(f"\nℹ Шинэ арилжааны өдөр нэмэгдээгүй тул {path} хөндөгдөөгүй")

    if any_error:
        sys.exit(2)


if __name__ == "__main__":
    if "--check" in sys.argv:
        run_check()
    elif "--sanitize" in sys.argv:
        run_sanitize()
    else:
        run_fetch()
