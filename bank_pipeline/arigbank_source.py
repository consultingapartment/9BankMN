#!/usr/bin/env python3
"""
arigbank_source.py — Ариг банкны улирлын санхүүгийн тайланг arigbank.mn-ээс авна.

Сайт Next.js (App Router), хуудас нь client component: сервер HTML-д тоо БАЙХГҮЙ
(2026/11-д шалгасан). Хуудас ачаалахдаа CMS API-аас БҮХ тайлангийн жагсаалтыг нэг
JSON-оор татдаг:
    {"status":"success","0":{"list":[{id, title, cat_id, year, season, content, uzuulelt, file…}]}}
    cat_id 18 = Улирлын санхүүгийн тайлан — `content` = Word-оос хуулсан HTML хүснэгт
                (Балансын зүйл | 9/30/2026 …, орлогын тайлан), `uzuulelt` = зохистой харьцаа
    cat_id 29 = улирлын PDF, 16 = жилийн тайлан, 19 = жилийн эцсийн, 20 = аудитлагдсан
Дүн: САЯ ₮. Улирал сонгоход дахин хүсэлт явдаггүй (жагсаалтаас шүүдэг).

API: https://www.arigbank.mn/api/mn/report (хуудасны JS-ээс). ARIG_API_URL-аар солиж болно.
API ажиллахгүй бол хуудасны HTML/RSC-ээс хүснэгт хайх нөөц арга руу шилжинэ.

Хүснэгт бүрийн улирлыг дараах дарааллаар тогтооно:
    1. Хүснэгтийн толгойн огноо ("Балансын зүйл | 9/30/2026")
    2. Ойролцоох гарчиг ("Улирлын санхүүгийн тайлан 2026-3")
    3. Ойролцоох JSON талбар (year/quarter)
Хуудасны бусад хэсэг (buildId гэх мэт) байнга өөрчлөгддөг тул sha-г БҮХ хуудаснаас
биш, тухайн улирлын хүснэгтийн ТЕКСТЭЭС бодно — ингэснээр тайлан өөрчлөгдөөгүй бол
"засварласан" гэж андуурахгүй.

    python3 arigbank_source.py --from-json arig_api.json --list   # API хариуг сүлжээгүй
    python3 arigbank_source.py --list                    # олдсон улирлууд
    python3 arigbank_source.py --probe 2026 3            # нэг улирлыг задлаад хэвлэнэ
    python3 arigbank_source.py --save page.html          # хуудас/API хариуг хадгалах
    python3 arigbank_source.py --from-html page.html --list   # сүлжээгүй
"""
from __future__ import annotations

import argparse
import hashlib
import html as htmlmod
import json
import os
import re
import sys
from pathlib import Path

from bs4 import BeautifulSoup

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bank_financials_bot as bot  # noqa: E402

BANK = "Ариг банк"
TICKER = "ARIG"
SITE = "https://www.arigbank.mn"
PAGES = [f"{SITE}/mn/about/report?section=2", f"{SITE}/mn/about/report", f"{SITE}/about/report?section=2"]
HEADERS = {
    "accept": "text/html,application/xhtml+xml,*/*;q=0.8",
    "accept-language": "mn,en-US;q=0.9,en;q=0.8",
    "referer": f"{SITE}/mn",
    "cookie": "NEXT_LOCALE=mn",
    "sec-fetch-dest": "document",
    "sec-fetch-mode": "navigate",
    "sec-fetch-site": "same-origin",
    "upgrade-insecure-requests": "1",
    "user-agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"),
}
# Хуудасны JS (app/[locale]/about/report/page-*.js, 2026/11):
#   fetch("https://www.arigbank.mn/api/" + locale + "/report") → t[0].list → cat_id === 18
API_URLS: list[str] = [f"{SITE}/api/mn/report"]
QUARTERLY_CAT = 18
QEND = {(3, 31): 1, (6, 30): 2, (9, 30): 3, (12, 31): 4}
MIN_LABELS = 8

# Зөвхөн баланс/орлогын тайлангийн хүснэгт; бусад (ЧАНАРГҮЙ АКТИВЫГ БУУРУУЛАХ ЗОРИЛТ,
# зохистой харьцаа) нь ижил огноотой ч workbook-т орох ёсгүй.
STATEMENT_KEYS = (
    "балансын зүйл",
    "нийт хөрөнгийн дүн",
    "нийт хөрөнгө",
    "орлого, зардлын зүйл",
    "хүүгийн орлого",
    "татварын дараах ашиг",
    "нийт өр төлбөр",
    "зээл (цэвэр",
)
SKIP_KEYS = ("зорилт", "гүйцэтгэл", "зохистой харьцаа", "харьцааны шалгуур")

# Шугаман хугацаатай (backtracking гацахгүй) JSON тэмдэгт мөрийн regex
PUSH_RE = re.compile(r'self\.__next_f\.push\(\[\s*1\s*,\s*("[^"\\]*(?:\\.[^"\\]*)*")\s*\]\)', re.S)
JSON_STR_RE = re.compile(r'"([^"\\]*(?:\\.[^"\\]*)*)"', re.S)
TABLE_RE = re.compile(r"<table\b.*?</table\s*>", re.S | re.I)
MDY_RE = re.compile(r"\b(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(20\d\d)\b")
YMD_RE = re.compile(r"\b(20\d\d)\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})\b")
TITLE_RE = re.compile(r"санхүүгийн\s+тайлан\s*(20\d\d)\s*[-–—/ ]\s*([1-4])(?!\d)", re.I)
YQ_JSON_RE = re.compile(
    r'"(?:year|on|он)"\s*:\s*"?(20\d\d)"?.{0,200}?"(?:quarter|season|uliral|улирал)"\s*:\s*"?([1-4])"?',
    re.S | re.I,
)


# ── сүлжээ ────────────────────────────────────────────────────────────────
def http_get(url: str, extra: dict | None = None, timeout: int = 60):
    """bot.safe_get ашиглан Retry + SSLError нөөцтэй татна."""
    r = bot.safe_get(url, headers={**HEADERS, **(extra or {})}, timeout=timeout)
    r.raise_for_status()
    return r


def fetch_texts() -> list[str]:
    """Хуудасны HTML ба RSC (flight) хариу — хоёуланг нь буцаана."""
    out, last = [], None
    for url in PAGES:
        try:
            out.append(http_get(url).text)
        except Exception as e:  # noqa: BLE001
            last = e
            continue
        try:
            out.append(http_get(url, {"RSC": "1", "accept": "*/*"}).text)
        except Exception:  # noqa: BLE001
            pass
        if any("<table" in t.lower() or "балансын" in t.lower() for t in out):
            break
    if not out:
        raise RuntimeError(f"Ариг банкны хуудас татагдсангүй ({last})")
    return out


# ── хуудаснаас хүснэгт ялгах ──────────────────────────────────────────────
def _jstr(s: str) -> str | None:
    try:
        return json.loads(s if s.startswith('"') else f'"{s}"')
    except ValueError:
        return None


def flight_text(page: str) -> str:
    """self.__next_f.push([1,"…"]) хэсгүүдийг нэгтгэсэн RSC текст."""
    parts = [_jstr(m.group(1)) for m in PUSH_RE.finditer(page)]
    return "".join(p for p in parts if p)


def _render(node) -> str:
    """RSC React элемент (["$","td",key,{children…}]) → HTML."""
    if isinstance(node, str):
        return "" if node.startswith("$") and len(node) < 12 else htmlmod.escape(node)
    if isinstance(node, (int, float)) and not isinstance(node, bool):
        return str(node)
    if isinstance(node, list):
        if len(node) >= 4 and node[0] == "$" and isinstance(node[1], str):
            tag, props = node[1], node[3] if isinstance(node[3], dict) else {}
            inner = (
                props.get("dangerouslySetInnerHTML", {}).get("__html")
                if isinstance(props.get("dangerouslySetInnerHTML"), dict)
                else None
            )
            body = inner if isinstance(inner, str) else _render(props.get("children"))
            if re.fullmatch(r"[a-z][a-z0-9]*", tag):
                attrs = "".join(
                    f' {k}="{htmlmod.escape(str(v))}"'
                    for k, v in props.items()
                    if k in ("colSpan", "rowSpan") and isinstance(v, (int, str))
                )
                return f"<{tag}{attrs}>{body}</{tag}>"
            return body
        return "".join(_render(x) for x in node)
    if isinstance(node, dict):
        return _render(node.get("children"))
    return ""


def _flight_elements(flight: str) -> list[str]:
    html_parts = []
    for line in flight.splitlines():
        m = re.match(r"^[0-9a-f]+:(\[.*)$", line.strip())
        if not m or '"table"' not in m.group(1):
            continue
        try:
            html_parts.append(_render(json.loads(m.group(1))))
        except ValueError:
            continue
    return html_parts


def html_sources(texts: list[str]) -> list[str]:
    """HTML/RSC текстүүдээс <table>-тэй HTML хэсгүүдийг давхардалгүй гаргана."""
    srcs: list[str] = []
    seen_layers: set[int] = set()
    for t in texts:
        layers = [t]
        fl = flight_text(t)
        if fl and fl != t:
            layers.append(fl)
        for layer in layers:
            lid = hash(layer)
            if lid in seen_layers:
                continue
            seen_layers.add(lid)
            low_layer = layer.lower()
            has_tbl = "<table" in low_layer
            has_esc_tbl = "\\u003ctable" in low_layer
            if has_tbl:
                srcs.append(layer)
            if (has_tbl and "\\" in layer) or has_esc_tbl:
                for m in JSON_STR_RE.finditer(layer):
                    s = m.group(1)
                    sl = s.lower()
                    if "<table" in sl or "\\u003ctable" in sl:
                        d = _jstr(s)
                        if d and "<table" in d.lower():
                            srcs.append(d)
            if '"table"' in layer:
                srcs.extend(h for h in _flight_elements(layer) if "<table" in h.lower())
    return srcs


def _date_period(text: str) -> list[tuple[int, int]]:
    out = []
    for mth, d, y in MDY_RE.findall(text):
        q = QEND.get((int(mth), int(d)))
        if q:
            out.append((int(y), q))
    for y, mth, d in YMD_RE.findall(text):
        q = QEND.get((int(mth), int(d)))
        if q:
            out.append((int(y), q))
    return out


def _cells_expanded(tr) -> list[str]:
    """Мөрийн <td>/<th> нүднүүдийг colspan-ийг харгалзан текст жагсаалт болгоно."""
    out = []
    for c in tr.find_all(["td", "th"]):
        t = c.get_text(" ", strip=True).replace("\xa0", " ").replace("\u202f", " ")
        t = re.sub(r"\s+", " ", t).strip()
        try:
            span = max(1, min(20, int(c.get("colspan") or c.get("colSpan") or 1)))
        except (TypeError, ValueError):
            span = 1
        out.append(t)
        if span > 1:
            out.extend([""] * (span - 1))
    return out


def _num(s: str):
    if not s or "%" in s:
        return None
    s_clean = s.replace(" ", "").replace("\u202f", "").replace("\xa0", "")
    if not re.search(r"\d", s_clean) or bot.CYRILLIC_RE.search(s_clean):
        return None
    if re.fullmatch(r"(\d+\.){1,4}", s_clean) or re.fullmatch(r"\d+(\.\d+){2,}\.?", s_clean):
        return None  # "1.2." / "1.4.2" мөрийн дугаар
    if MDY_RE.fullmatch(s_clean) or YMD_RE.fullmatch(s_clean):
        return None
    return bot.parse_numeric_cell(s_clean)


def _is_statement_table(ttext_low: str) -> bool:
    return any(k in ttext_low for k in STATEMENT_KEYS) and not any(k in ttext_low for k in SKIP_KEYS)


def parse_table(table_html: str) -> tuple[dict[str, float], list[tuple[int, int]]]:
    """Нэг HTML хүснэгт → ({шошго: утга}, толгойд байсан улирлын огноонууд).
    Олон огнооны баганатай бол ХАМГИЙН СҮҮЛИЙН огнооны баганын яг индексийг авна."""
    soup = BeautifulSoup(table_html, "html.parser")
    raw: dict[str, float] = {}
    seen: set[str] = set()
    dates_all: list[tuple[int, int]] = []
    col_dates_map: dict[int, tuple[int, int]] = {}  # grid_col_idx -> period

    for tr in soup.find_all("tr"):
        cells = _cells_expanded(tr)
        row_date_cols: dict[int, tuple[int, int]] = {}
        for idx, c in enumerate(cells):
            ps = _date_period(c)
            if ps:
                row_date_cols[idx] = ps[-1]
        if row_date_cols:
            dates_all.extend(row_date_cols.values())
            col_dates_map = row_date_cols
            continue

        li = next((i for i, c in enumerate(cells) if len(c) > 3 and bot.CYRILLIC_RE.search(c)), None)
        if li is None:
            continue

        val = None
        if len(col_dates_map) > 1:
            # Хамгийн сүүлийн огнооны яг баганаас авна (хоосон биш бол)
            target_idx = max(col_dates_map, key=lambda idx: col_dates_map[idx])
            if target_idx > li and target_idx < len(cells):
                val = _num(cells[target_idx])
        if val is None:
            nums = [n for n in (_num(c) for c in cells[li + 1:]) if n is not None]
            if not nums:
                continue
            if len(col_dates_map) > 1 and len(nums) == len(col_dates_map):
                ordered = [col_dates_map[k] for k in sorted(col_dates_map)]
                val = nums[ordered.index(max(ordered))]
            else:
                val = nums[-1]

        label = re.sub(r"\s*\[\(.*?\)\]|\s*\([0-9+\-– ]+\)\s*$", "", cells[li]).strip(" .:")
        n = bot.normalize_row_label(label)
        if n in bot.SECTION_HEADER_LABELS or n in seen:
            continue
        seen.add(n)
        raw[label] = val
    return raw, dates_all


def extract_periods(texts: list[str]) -> dict[tuple[int, int], dict]:
    """{(он, улирал): {"raw": {…}, "tables": [html…]}} — нэг улиралд олон хүснэгт
    (баланс, орлого) байвал нэгтгэнэ."""
    found: dict[tuple[int, int], dict] = {}
    seen_tables: set[str] = set()
    for src in html_sources(texts):
        for m in TABLE_RE.finditer(src):
            tbl = m.group(0)
            ttext = BeautifulSoup(tbl, "html.parser").get_text(" ", strip=True)
            key = hashlib.sha1(ttext.encode("utf-8")).hexdigest()
            if key in seen_tables:
                continue
            seen_tables.add(key)
            if not _is_statement_table(ttext.lower()):
                continue
            raw, dates = parse_table(tbl)
            if len(raw) < 3:
                continue
            period = max(dates) if dates else None
            if period is None:
                before = BeautifulSoup(src[max(0, m.start() - 3000):m.start()], "html.parser").get_text(" ")
                tm = TITLE_RE.findall(before)
                if tm:
                    period = (int(tm[-1][0]), int(tm[-1][1]))
                else:
                    jm = YQ_JSON_RE.findall(src[max(0, m.start() - 3000):m.start()])
                    period = (int(jm[-1][0]), int(jm[-1][1])) if jm else None
            if period is None:
                continue
            slot = found.setdefault(period, {"raw": {}, "tables": []})
            for k, v in raw.items():
                slot["raw"].setdefault(k, v)
            slot["tables"].append(tbl)
    for slot in found.values():
        bot.aggregate_npl_categories(slot["raw"])
    return found


# ── CMS API (үндсэн эх сурвалж) ─────────────────────────────────────────
def api_urls() -> list[str]:
    env = [u.strip() for u in os.environ.get("ARIG_API_URL", "").split(",") if u.strip()]
    return env + [u for u in API_URLS if u not in env]


def fetch_api() -> dict | None:
    last = None
    for url in api_urls():
        try:
            js = http_get(
                url,
                {
                    "accept": "application/json, text/plain, */*",
                    "sec-fetch-dest": "empty",
                    "sec-fetch-mode": "cors",
                },
            ).json()
        except Exception as e:  # noqa: BLE001
            last = e
            continue
        if api_list(js):
            return js
    if last:
        print(f"  ⚠ Ариг банкны API: {last}")
    return None


def api_list(js) -> list[dict]:
    """Хариуны бүтцээс жагсаалтыг олно ({"0":{"list":[…]}}, {"data":[…]}, […] гэх мэт)."""
    if isinstance(js, list) and js and isinstance(js[0], dict) and "cat_id" in js[0]:
        return js
    if isinstance(js, dict):
        for v in js.values():
            r = api_list(v)
            if r:
                return r
    return []


def _item_period(it: dict, tables_dates: list) -> tuple[int, int] | None:
    """Хүснэгтийн огноо > гарчиг ("…тайлан 2026-3") > year+season. CMS-ийн year талбар
    хуучин мөрүүдэд буруу (2018-2 → 2008-01-01) тул хамгийн сүүлд."""
    if tables_dates:
        return max(tables_dates)
    m = re.search(r"(20\d\d)\s*[-–—/]\s*([1-4])(?!\d)", str(it.get("title") or ""))
    if m:
        return int(m.group(1)), int(m.group(2))
    y, s_ = str(it.get("year") or "")[:4], str(it.get("season") or "").strip()
    if y.isdigit() and re.fullmatch(r"[1-4]", s_):
        return int(y), int(s_)
    return None


def _is_quarterly_cat(val) -> bool:
    try:
        return int(val) == QUARTERLY_CAT
    except (TypeError, ValueError):
        return False


def extract_api_periods(js) -> dict[tuple[int, int], dict]:
    """cat_id=18 мөр бүрийн `content` HTML → {(он, улирал): {raw, tables, id, updated_at, title}}.
    Англи хувилбар (кирилл шошгогүй) ба туслах хүснэгтийг алгасна; ижил улиралд хэд байвал
    хамгийн сүүлд засварласныг (None-ийг хоосон мөр гэж үзэж) авна."""
    out: dict[tuple[int, int], dict] = {}
    for it in api_list(js):
        if not _is_quarterly_cat(it.get("cat_id")) or not it.get("content"):
            continue
        html_ = str(it["content"])
        raw: dict[str, float] = {}
        dates: list[tuple[int, int]] = []
        tables: list[str] = []
        for m in TABLE_RE.finditer(html_):
            tbl = m.group(0)
            ttext_low = BeautifulSoup(tbl, "html.parser").get_text(" ", strip=True).lower()
            if not _is_statement_table(ttext_low):
                continue
            r, d = parse_table(tbl)
            dates += d
            tables.append(tbl)
            for k, v in r.items():
                raw.setdefault(k, v)
        if not any(bot.CYRILLIC_RE.search(k) for k in raw) or len(raw) < MIN_LABELS:
            continue
        p = _item_period(it, dates)
        if not p:
            continue
        bot.aggregate_npl_categories(raw)
        cur = out.get(p)
        if cur:
            cur_upd = str(cur.get("updated_at") or "")
            new_upd = str(it.get("updated_at") or "")
            if cur_upd > new_upd or (cur_upd == new_upd and len(cur["raw"]) >= len(raw)):
                continue
        out[p] = {
            "raw": raw,
            "tables": tables,
            "id": it.get("id"),
            "updated_at": it.get("updated_at"),
            "title": it.get("title"),
        }
    return out


# ── pipeline интерфейс ────────────────────────────────────────────────────
def parse_html(text: str, period: tuple[int, int] | None = None) -> dict[str, float]:
    """Хадгалсан хуудас/хүснэгт (.html) → хүссэн (эсвэл хамгийн сүүлийн) улирлын шошгууд."""
    per = extract_periods([text])
    if per:
        if period is not None:
            return per[period]["raw"] if period in per else {}
        return per[max(per)]["raw"]
    raw: dict[str, float] = {}
    for m in TABLE_RE.finditer(text):
        for k, v in parse_table(m.group(0))[0].items():
            raw.setdefault(k, v)
    bot.aggregate_npl_categories(raw)
    return raw


def parse_json_text(text: str, period: tuple[int, int] | None = None) -> dict[str, float] | None:
    try:
        js = json.loads(text)
    except ValueError:
        return None
    per = extract_api_periods(js)
    if not per:
        return None
    if period is not None:
        return per[period]["raw"] if period in per else {}
    return per[max(per)]["raw"]


def parse_file(path: Path, period: tuple[int, int] | None = None) -> dict[str, float]:
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".json", ".txt"):
        r = parse_json_text(path.read_text(encoding="utf-8", errors="replace"), period=period)
        if r is not None:
            return r
    if ext in (".html", ".htm", ".txt"):
        return parse_html(path.read_text(encoding="utf-8", errors="replace"), period=period)
    import capitron_source
    return capitron_source.parse_file(path, period=period)


def adapt_to_sheet(raw: dict[str, float]) -> dict[str, float]:
    return raw


def candidates_for(min_period, reports_dir: Path, texts: list[str] | None = None, api_json=None):
    src = "хуудас"
    if texts is None and api_json is None:
        api_json = fetch_api()
    per = extract_api_periods(api_json) if api_json is not None else {}
    if per:
        src = "API"
    else:
        if texts is None:
            print("  ⚠ Ариг банк: API хариу ирсэнгүй — хуудаснаас хайна (client хуудас тул ихэвчлэн хоосон)")
        per = extract_periods(texts if texts is not None else fetch_texts())
    good = {p: s for p, s in per.items() if len(s["raw"]) >= MIN_LABELS}
    if not good:
        return None, [], f"хүснэгт олдсонгүй ({len(per)} улирал, шошго хангалтгүй)"
    top = max(good)
    recent_lbls = ", ".join(f"{y}Q{q}" for y, q in sorted(good)[-4:])
    heading = f"{top[0]} оны {top[1]}-р улирал ({src}; сайт дээр {len(good)} улирал: {recent_lbls})"
    if top < min_period:
        return top, [], heading
    slot = good[top]
    body = "\n".join(slot["tables"])
    canon = BeautifulSoup(body, "html.parser").get_text(" ", strip=True)
    sha = hashlib.sha256(canon.encode("utf-8")).hexdigest()
    d = reports_dir / f"{top[0]}Q{top[1]}"
    d.mkdir(parents=True, exist_ok=True)
    path = d / f"{TICKER}_{sha[:10]}.html"
    if not path.exists():
        tmp = path.with_suffix(".html.tmp")
        tmp.write_text(
            f"<!-- {SITE} {top[0]}Q{top[1]} -->\n<h2>Улирлын санхүүгийн тайлан {top[0]}-{top[1]}</h2>\n{body}\n",
            encoding="utf-8",
        )
        os.replace(tmp, path)
    src_url = f"API (cat_id={QUARTERLY_CAT}, id {slot['id']})" if src == "API" else PAGES[0]
    print(f"  · {path.name}: {len(slot['raw'])} шошго")
    cand = {"url": src_url, "path": path, "sha": sha, "raw": slot["raw"], "dates": {top}, "audited": False}
    return top, [cand], heading


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--probe", nargs=2, type=int, metavar=("YEAR", "QUARTER"))
    ap.add_argument("--save", default=None, help="татсан хуудас/API хариуг хадгалах")
    ap.add_argument("--from-html", default=None)
    ap.add_argument("--from-json", default=None, help="DevTools-оос хадгалсан API хариу")
    a = ap.parse_args()
    if a.from_json:
        js = json.loads(Path(a.from_json).read_text(encoding="utf-8"))
        return _report(extract_api_periods(js), a)
    if not a.from_html and api_urls():
        js = fetch_api()
        if js is not None:
            if a.save:
                Path(a.save).write_text(json.dumps(js, ensure_ascii=False), encoding="utf-8")
                print(f"✓ API хариу -> {a.save}")
            per = extract_api_periods(js)
            if per:
                return _report(per, a)
    if a.from_html:
        texts = [Path(a.from_html).read_text(encoding="utf-8", errors="replace")]
    else:
        texts = fetch_texts()
        if a.save:
            Path(a.save).write_text("\n<!-- ===== -->\n".join(texts), encoding="utf-8")
            print(f"✓ хуудас -> {a.save}")
    return _report(extract_periods(texts), a)


def _report(per, a):
    if a.probe:
        p = tuple(a.probe)
        if p not in per:
            sys.exit(f"{p[0]}Q{p[1]} олдсонгүй. Олдсон: {sorted(per)}")
        print(f"{len(per[p]['raw'])} шошго (сая ₮):")
        for k, v in per[p]["raw"].items():
            print(f"  {k[:70]:70} {v:>18,.2f}")
        return
    print(f"Олдсон улирал: {len(per)}")
    for p in sorted(per):
        r = per[p]["raw"]
        tot = next((v for k, v in r.items() if "нийт хөрөнгийн" in k.lower()), None)
        print(f"  {p[0]}Q{p[1]}  {len(r):3} шошго  нийт хөрөнгө: {tot if tot is None else f'{tot:,.2f}'}")


if __name__ == "__main__":
    main()
