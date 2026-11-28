#!/usr/bin/env python3
"""
fetch_prices.py — 5 банкны (SBM, XAC, TDB, GLMT, KHAN) арилжааны түүхийг
open.mse.mn/securities/{ID}/tab/tradeinfo-оос татаж, data/price_data.json-той нэгтгэнэ.

Компанийн ID (open.mse.mn/securities/{ID}):
    564 = Төрийн банк (SBM)
    568 = ХасБанк (XAC)
    567 = ХХБ (TDB)
    562 = Голомт (GLMT)
    563 = Хаан банк (KHAN)

Ажиллуулах:
    pip install -r requirements.txt
    python3 scripts/fetch_prices.py            # бүрэн түүхийг татаж нэгтгэнэ
    python3 scripts/fetch_prices.py --check     # татахгүй, зөвхөн одоогийн байдлыг хэвлэнэ
"""
import sys
import json
import time
from pathlib import Path

import requests
from bs4 import BeautifulSoup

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

SESSION = requests.Session()
SESSION.headers.update(HEADERS)


def init_session_token(company_id: int) -> str:
    page_url = f"{BASE_URL}/securities/{company_id}"
    r_page = SESSION.get(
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

    r_tok = SESSION.post(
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
        date = str(item.get("dates") or "").strip()[:10]
        if not date or date in seen:
            continue
        try:
            open_ = float(item["OpeningPrice"])
            high = float(item["HighPrice"])
            low = float(item["LowPrice"])
            close = float(item["ClosingPrice"])
            vol = float(item["Volume"])
        except (KeyError, TypeError, ValueError):
            continue
        if open_ == 0 and close == 0:  # block trade — candlestick-ыг гажуудуулна
            continue
        seen.add(date)
        records.append({
            "date": date,
            "open": open_,
            "high": high,
            "low": low,
            "close": close,
            "volume": vol,
        })
    return records


def parse_history_table(soup: BeautifulSoup) -> list[dict]:
    table = soup.find("table", id="trading_history_table")
    if not table:
        return []

    records, seen = [], set()
    for tr in table.select("tbody tr.trading-history-row"):
        tds = [td.get_text(strip=True) for td in tr.find_all("td")]
        if len(tds) < 6:
            continue
        date = tds[1]
        if not date or date in seen:
            continue
        try:
            open_ = float(tds[2].replace(",", ""))
            close = float(tds[3].replace(",", ""))
            low_str, high_str = [p.strip() for p in tds[4].split("-", 1)]
            low = float(low_str.replace(",", ""))
            high = float(high_str.replace(",", ""))
            vol = float(tds[5].replace(",", ""))
        except ValueError:
            continue
        if open_ == 0 and close == 0:
            continue
        seen.add(date)
        records.append({
            "date": date,
            "open": open_,
            "high": high,
            "low": low,
            "close": close,
            "volume": vol,
        })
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
        return SESSION.get(tab_url, headers=req_headers, timeout=30)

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


def load_existing() -> dict:
    if DATA_FILE.exists():
        return json.loads(DATA_FILE.read_text(encoding="utf-8"))
    return {}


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


def merge(old: list[dict], new: list[dict]):
    existing = {r["date"] for r in old}
    added = [r for r in new if r["date"] not in existing]
    combined = sorted(old + added, key=lambda r: r["date"])
    return combined, len(added)


def run_check():
    price = load_existing()
    for bank, info in BANKS.items():
        recs = price.get(bank, {"date": []})
        n = len(recs["date"])
        last_date = recs["date"][-1] if n else "—"
        last_close = recs["close"][-1] if n else "—"
        print(f"  {info['ticker']:5} ({bank:12}): {n:4} өдөр | сүүлийн: {last_date}  хаалт={last_close}")


def run_fetch():
    price = load_existing()
    total_added = 0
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
        combined, added = merge(old, history)
        price[bank] = to_columnar(combined)
        total_added += added
        last = combined[-1]
        print(f"  {len(old)} → {len(combined)} өдөр (+{added}) | сүүлийн: {last['date']}  хаалт={last['close']}")
        time.sleep(1.5)  # эелдэг байдлаар татах, сервэрт даралт үзүүлэхгүй

    DATA_FILE.parent.mkdir(parents=True, exist_ok=True)
    DATA_FILE.write_text(json.dumps(price, ensure_ascii=False), encoding="utf-8")
    print(f"\n✓ {DATA_FILE} бичигдлээ (нийт +{total_added} шинэ өдөр)")

    # GitHub Actions-д алдаа гарсныг мэдэгдэх (workflow "continue but flag" хийж чадна)
    if any_error:
        sys.exit(2)


if __name__ == "__main__":
    if "--check" in sys.argv:
        run_check()
    else:
        run_fetch()
