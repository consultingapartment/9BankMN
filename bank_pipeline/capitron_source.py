#!/usr/bin/env python3
"""
capitron_source.py — Капитрон банкны улирлын тайланг capitronbank.mn-ийн WordPress
REST API-аас олж, татаж, (шошго -> утга) болгон задална.

Эх сурвалж (сайтын "Бидний тухай → Тайлан" хэсэг өөрөө ингэж дууддаг):
    https://www.capitronbank.mn/admin//wp-json/wp/v2/posts?_embed=true&categories=43&per_page=100
    https://www.capitronbank.mn/admin//wp-json/wp/v2/posts?_embed=true&categories=44&per_page=100

Хоёр хэлбэрийг хоёуланг нь зэрэг шалгаж, ХАМГИЙН ШИНЭ улирлыг сонгоно:
    1. Нийтлэлийн HTML хүснэгт (ангилал 44: "Балансын зүйл | 2026.I | 2026.II | 2026.III")
       — толгойн баганын ЯГ индексээр уншина (нэмэлт "Өөрчлөлт" багана эсвэл хоосон
       2026.IV толгой байсан ч өмнөх улирлууд эвдрэхгүй).
    2. .pdf/.xlsx/.xls хавсралт (content, _embedded, acf, media)
       — хэрэв Q4/аудитлагдсан тайлан PDF/XLSX хэлбэрээр түрүүлж гарсан бол хуучин
       HTML хүснэгтэнд дарагдахгүй, шинэ хавсралтыг автоматаар авна.

Бие даан ажиллуулах:
    python3 capitron_source.py --list
    python3 capitron_source.py --latest --out reports
    python3 capitron_source.py --dump-json resp.json
    python3 capitron_source.py --from-json resp.json --list
"""
from __future__ import annotations

import argparse
import hashlib
import html
import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import unquote, urljoin

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bank_financials_bot as bot  # noqa: E402

BANK = "Капитрон"
TICKER = "CAPITRON"
SITE = "https://www.capitronbank.mn"
API = SITE + "/admin//wp-json/wp/v2"
CATEGORIES = (43, 44)
HEADERS = {
    "accept": "application/json, */*",
    "accept-language": "mn,en-US;q=0.9,en;q=0.8",
    "referer": SITE + "/about/20?lang=&type=about",
    "user-agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"),
}
FILE_RE = re.compile(r"https?://[^\s\"'<>()]+?\.(?:pdf|xlsx|xls)(?:\?[^\s\"'<>]*)?", re.I)
REL_FILE_RE = re.compile(r"""(?:href|src|data)\s*=\s*["']([^"']+?\.(?:pdf|xlsx|xls)(?:\?[^"']*)?)["']""", re.I)


# ── HTTP ──────────────────────────────────────────────────────────────────
def http_get(url: str, timeout: int = 60):
    """bot.safe_get ашиглан Retry + SSLError нөөцтэй татна; /admin// алдаа өгвөл
    /admin/ хувилбараар дахин оролдоно."""
    r = bot.safe_get(url, headers=HEADERS, timeout=timeout)
    if r.status_code >= 400 and "/admin//" in url:
        r = bot.safe_get(url.replace("/admin//", "/admin/"), headers=HEADERS, timeout=timeout)
    r.raise_for_status()
    return r


def fetch_posts(category: int) -> list[dict]:
    """Тухайн ангиллын БҮХ нийтлэл (100-аас олон бол хуудаслана)."""
    posts, page = [], 1
    while True:
        r = http_get(f"{API}/posts?_embed=true&categories={category}&per_page=100&page={page}")
        batch = r.json()
        if not isinstance(batch, list):
            break
        for p in batch:
            if isinstance(p, dict):
                p["_category"] = category
                posts.append(p)
        try:
            total_pages = int(r.headers.get("X-WP-TotalPages", "1") or 1)
        except (TypeError, ValueError):
            total_pages = 1
        if page >= total_pages or not batch:
            break
        page += 1
    return posts


def fetch_media_children(post_id: int) -> list[str]:
    try:
        r = http_get(f"{API}/media?parent={post_id}&per_page=100")
        return [m.get("source_url", "") for m in r.json() if isinstance(m, dict) and m.get("source_url")]
    except Exception:  # noqa: BLE001
        return []


# ── Нийтлэлээс файл, улирал олох ──────────────────────────────────────────
def _walk_strings(obj):
    if isinstance(obj, str):
        yield obj
    elif isinstance(obj, dict):
        for v in obj.values():
            yield from _walk_strings(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk_strings(v)


def post_files(post: dict) -> list[str]:
    """Нийтлэлийн аль ч хэсэгт (content, excerpt, acf, _embedded …) байгаа файлын URL."""
    found = []
    for s in _walk_strings(post):
        s = html.unescape(s).replace("\\/", "/")
        for u in FILE_RE.findall(s):
            found.append(u)
        for u in REL_FILE_RE.findall(s):
            found.append(urljoin(SITE + "/", u))
    out = []
    for u in found:
        u = u.strip()
        if u not in out:
            out.append(u)
    return out


def post_text(post: dict) -> str:
    def rendered(k):
        v = post.get(k)
        return v.get("rendered", "") if isinstance(v, dict) else str(v or "")
    t = " ".join([rendered("title"), rendered("excerpt"), rendered("content")])
    t = re.sub(r"<[^>]+>", " ", html.unescape(t))
    return re.sub(r"\s+", " ", t).strip()


ROMAN = {"i": 1, "ii": 2, "iii": 3, "iv": 4}
QEND = {(3, 31): 1, (6, 30): 2, (9, 30): 3, (12, 31): 4}


def detect_period(*texts: str) -> tuple[int, int] | None:
    """Текстээс (он, улирал). Хамгийн тодорхой хэлбэрээс эхэлнэ."""
    t = " ".join(unquote(x) for x in texts if x)
    t = re.sub(r"[_\-]+", " ", t)
    tl = t.lower()
    m = re.search(r"(20\d\d)\s*[./]\s*(\d{1,2})\s*[./]\s*(\d{1,2})", t)
    if m and (int(m.group(2)), int(m.group(3))) in QEND:
        return int(m.group(1)), QEND[(int(m.group(2)), int(m.group(3)))]
    m = re.search(r"(20\d\d)\s*оны\s*(\d{1,2})\s*(?:дугаар|дүгээр|-?р)?\s*сарын\s*(\d{1,2})", tl)
    if m and (int(m.group(2)), int(m.group(3))) in QEND:
        return int(m.group(1)), QEND[(int(m.group(2)), int(m.group(3)))]
    m = re.search(r"(20\d\d)\s*(?:оны|он)?\s*(iv|iii|ii|i)\s*(?:улирал|улирлын)", tl)
    if m:
        return int(m.group(1)), ROMAN[m.group(2)]
    m = re.search(r"(20\d\d)\s*(?:оны|он)?\s*([1-4])\s*(?:-?р|дугаар|дүгээр)?\s*(?:улирал|улирлын)", tl)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.search(r"\bq([1-4])\s*(20\d\d)\b|\b(20\d\d)\s*q([1-4])\b", tl)
    if m:
        return (int(m.group(2)), int(m.group(1))) if m.group(1) else (int(m.group(3)), int(m.group(4)))
    y = re.search(r"(20\d\d)", t)
    if y:
        year = int(y.group(1))
        if re.search(r"хагас\s*жил|h1\b", tl):
            return year, 2
        if re.search(r"9\s*сар", tl):
            return year, 3
        if re.search(r"жилийн\s*(?:эцсийн)?|аудитлагдсан|санхүүгийн\s*жил|annual", tl):
            return year, 4
    return None


def list_reports(posts: list[dict] | None = None, with_media: bool = True) -> list[dict]:
    """[{period, title, date, category, files, audited, post_id}] — шинэ нь эхэндээ."""
    if posts is None:
        posts = fetch_all_posts()
    out = []
    for p in posts:
        files = post_files(p)
        if with_media and not files and p.get("id"):
            files = [u for u in fetch_media_children(p["id"]) if re.search(r"\.(pdf|xlsx?)($|\?)", u, re.I)]
        text = post_text(p)
        title = re.sub(r"<[^>]+>", "", html.unescape((p.get("title") or {}).get("rendered", "")))
        per_file = {}
        for f in files:
            per_file[f] = detect_period(Path(f.split("?")[0]).name) or detect_period(title, text)
        period = detect_period(title) or detect_period(text) or next((v for v in per_file.values() if v), None)
        out.append({
            "post_id": p.get("id"),
            "title": title.strip(),
            "date": p.get("date"),
            "category": p.get("_category"),
            "period": period,
            "files": per_file,
            "audited": bool(re.search(r"аудит", title + " " + text, re.I)),
            "link": p.get("link"),
        })
    out.sort(key=lambda r: (r["period"] or (0, 0), r["date"] or ""), reverse=True)
    return out


# ── Файл задлах ───────────────────────────────────────────────────────────
NUM_TOKEN = r"\(?-?\d{1,3}(?:[ ,]\d{3})*(?:\.\d+)?\)?|\(?-?\d+(?:\.\d+)?\)?|-"
LINE_RE = re.compile(
    rf"^\s*(?:[\d.]+\s+)?(?P<label>[^\d()\-][^\d]*?[А-Яа-яӨөҮүЁё)][^\d]*?)\s+(?P<nums>(?:(?:{NUM_TOKEN})\s*)+)$"
)


def _split_nums(s: str) -> list[float | None]:
    toks = re.findall(NUM_TOKEN, s)
    return [bot.parse_numeric_cell(t.replace(" ", "")) for t in toks]


def parse_pdf(path: Path) -> dict[str, float]:
    """Текст давхаргатай PDF-ийн хүснэгт ба мөрүүдээс (шошго -> баруун талын утга) задална."""
    import pdfplumber
    raw: dict[str, float] = {}
    seen: set[str] = set()
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for tbl in page.extract_tables() or []:
                for row in tbl:
                    cells = [c for c in row if c not in (None, "")]
                    lab = next(
                        (c for c in cells if isinstance(c, str) and bot.CYRILLIC_RE.search(c) and len(c.strip()) > 3),
                        None,
                    )
                    if not lab:
                        continue
                    nums = [bot.parse_numeric_cell(str(c).replace(" ", "")) for c in cells[cells.index(lab) + 1:]]
                    nums = [n for n in nums if n is not None]
                    _add(raw, seen, lab, nums)
            for line in (page.extract_text() or "").splitlines():
                m = LINE_RE.match(line.strip())
                if not m:
                    continue
                nums = [n for n in _split_nums(m.group("nums")) if n is not None]
                _add(raw, seen, m.group("label"), nums)
    bot.aggregate_npl_categories(raw)
    return raw


def _add(raw, seen, label, nums):
    if not nums:
        return
    label = re.sub(r"\s+", " ", str(label).replace("\n", " ")).strip(" .:")
    n = bot.normalize_row_label(label)
    if n in bot.SECTION_HEADER_LABELS or n in seen or len(n) < 4:
        return
    seen.add(n)
    raw[label] = nums[-1]


def parse_file(path: Path, period: tuple[int, int] | None = None) -> dict[str, float]:
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".html", ".htm"):
        return parse_html(path.read_text(encoding="utf-8", errors="replace"), period=period)
    if ext == ".json":
        per = posts_table_periods(json.loads(path.read_text(encoding="utf-8")))
        if not per:
            return {}
        if period is not None:
            return adapt_to_sheet(per[period]["raw"]) if period in per else {}
        return adapt_to_sheet(per[max(per)]["raw"])
    return _parse_file_binary(path)


def _parse_file_binary(path: Path) -> dict[str, float]:
    if path.suffix.lower() == ".pdf":
        return parse_pdf(path)
    import pandas as pd
    raw: dict[str, float] = {}
    with pd.ExcelFile(path) as xls:
        for sh in xls.sheet_names:
            bot.extract_sheet_labels(pd.read_excel(xls, sheet_name=sh, header=None), raw)
    bot.aggregate_npl_categories(raw)
    return raw


def _excel_file_dates(path: Path) -> set[tuple[int, int]]:
    """Татаж авсан .xls/.xlsx файлын доторх бодит улирлын огноог шалгана."""
    import pandas as pd
    found: set[tuple[int, int]] = set()
    try:
        with pd.ExcelFile(path) as xls:
            for sh in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sh, header=None, nrows=15)
                txt = " ".join(str(v) for v in df.values.ravel() if isinstance(v, str))
                for v in df.values.ravel():
                    if hasattr(v, "year") and hasattr(v, "month"):
                        txt += f" {v.year}/{v.month}/{getattr(v, 'day', 1)}"
                for y, mth, d in re.findall(r"(20\d\d)\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})", txt):
                    q = QEND.get((int(mth), int(d)))
                    if q:
                        found.add((int(y), q))
    except Exception:  # noqa: BLE001
        pass
    return found


def adapt_to_sheet(raw: dict[str, float]) -> dict[str, float]:
    """Капитрон sheet-ийн өвөрмөц мөрүүдэд эх тайлангийн мөрийг нэгтгэнэ.
    Аль хэдийн байгаа шошгыг дарахгүй (idempotent)."""
    out = dict(raw)
    low = {bot.normalize_row_label(k): v for k, v in raw.items()}

    def get(*names):
        for n in names:
            if n in low:
                return low[n]
        return None

    def put(label, val):
        nl = bot.normalize_row_label(label)
        if val is not None and nl not in low:
            out[label] = val
            low[nl] = val

    cur, dep = get("харилцах"), get("хадгаламж")
    if cur is not None and dep is not None:
        put("Харилцагчдын харилцах, хадгаламж", cur + dep)
    oth = [get("бусад санхүүгийн хөрөнгө"), get("бусад санхүүгийн бус хөрөнгө")]
    if any(v is not None for v in oth):
        put("Бусад хөрөнгө", sum(v for v in oth if v is not None))
    put("Хөрөнгө оруулалт (санхүүгийн)", get("хөрөнгө оруулалт"))
    ol = [get("бусад өр төлбөр"), get("бусад санхүүгийн өр төлбөр"), get("бусад санхүүгийн бус өр төлбөр")]
    if ol[0] is not None:
        put("Бусад өр төлбөр (репо, бусад)", ol[0])
    elif any(v is not None for v in ol[1:]):
        put("Бусад өр төлбөр (репо, бусад)", sum(v for v in ol[1:] if v is not None))
    put("Хуримтлагдсан ашиг, алдагдал", get("хуримтлагдсан ашиг", "хуримтлагдсан ашиг (алдагдал)"))
    put("ӨӨРИЙН ХӨРӨНГИЙН ДҮН", get("нийт өөрийн хөрөнгө", "өөрийн хөрөнгийн дүн"))
    put("НИЙТ ӨР ТӨЛБӨРИЙН ДҮН", get("нийт өр төлбөр", "өр төлбөрийн дүн"))
    put("НИЙТ ХӨРӨНГИЙН ДҮН", get("нийт хөрөнгө", "хөрөнгийн дүн"))
    put("Татварын өмнөх ашиг", get("татварын өмнөх ашиг алдагдал"))
    put("Татварын дараах ашиг", get("татварын дараах ашиг алдагдал"))
    return out


# ── Нийтлэлийн HTML хүснэгт (2026/11-д ажигласан үндсэн хэлбэр) ─────────────
COLQ_RE = re.compile(r"(20\d\d)\s*[./\- ]?\s*(I\s*V|I\s*I\s*I|I\s*I|I)(?![A-Za-z])", re.I)
COLQ2_RE = re.compile(r"(20\d\d)\s*[./\- ]?\s*Q\s*([1-4])\b|\bQ\s*([1-4])\s*[./\- ]?\s*(20\d\d)", re.I)
STATEMENT_KEYS = (
    "балансын зүйл",
    "нийт хөрөнгө",
    "хөрөнгийн дүн",
    "хүүгийн орлого",
    "хүүгийн цэвэр орлого",
    "татварын дараах",
    "татварын өмнөх",
    "цэвэр ашиг",
    "орлого, зардлын",
    "орлогын дэлгэрэнгүй",
    "орлогын тайлан",
    "тэнцлийн",
)
RATIO_KEYS = ("зохистой харьцаа", "харьцааны шалгуур")


def _col_period(text: str):
    t = (text or "").strip()
    if not t or len(t) > 45:
        return None
    m = COLQ_RE.search(t)
    if m:
        rq = re.sub(r"\s+", "", m.group(2)).lower()
        if rq in ROMAN:
            return int(m.group(1)), ROMAN[rq]
    m = COLQ2_RE.search(t)
    if m:
        return (int(m.group(1)), int(m.group(2))) if m.group(1) else (int(m.group(4)), int(m.group(3)))
    m = re.search(r"(20\d\d)\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})", t)
    if m and (int(m.group(2)), int(m.group(3))) in QEND:
        return int(m.group(1)), QEND[(int(m.group(2)), int(m.group(3)))]
    # "2026 оны 3-р улирал" / "2026 оны III улирал" гэх мэт толгойн нүд
    return detect_period(t)


def _cell_num(s: str):
    s = (s or "").replace("\xa0", " ").replace("\u202f", " ").strip()
    if "%" in s:
        return "pct"
    s_ns = s.replace(" ", "")
    if re.fullmatch(r"(\d+\.){1,4}", s_ns) or re.fullmatch(r"\d+(\.\d+){2,}\.?", s_ns):
        return None
    return bot.parse_numeric_cell(s_ns)


def _expand_tr(tr) -> list[str]:
    out = []
    for c in tr.find_all(["td", "th"]):
        t = re.sub(r"\s+", " ", c.get_text(" ", strip=True).replace("\xa0", " ").replace("\u202f", " ")).strip()
        try:
            span = max(1, min(20, int(c.get("colspan") or c.get("colSpan") or 1)))
        except (TypeError, ValueError):
            span = 1
        out.append(t)
        if span > 1:
            out.extend([""] * (span - 1))
    return out


def table_periods(content_html: str, context: str = "") -> dict[tuple[int, int], dict[str, float]]:
    """Нийтлэлийн content → {(он, улирал): {шошго: утга}}.
    Толгой мөрийн ЯГ баганын байрлалаар (col_map) уншина:
      • Баруун талд "Өөрчлөлт" / "Өөрчлөлт %" гэх нэмэлт багана байсан ч улирлын
        багана руу гулсахгүй;
      • Хоосон 2026.IV толгой нэмэгдсэн ч 2026.I–2026.III мөрүүд бүрэн уншигдана."""
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(content_html or "", "html.parser")
    out: dict[tuple[int, int], dict[str, float]] = {}

    for tbl in soup.find_all("table"):
        ttext = tbl.get_text(" ", strip=True).lower()
        if not any(k in ttext for k in STATEMENT_KEYS) or any(k in ttext for k in RATIO_KEYS):
            continue
        rows = [_expand_tr(tr) for tr in tbl.find_all("tr")]

        # Толгой мөрөөс (баганын индекс -> улирал) зураглал олох
        # Анхаар: шошгоны нүд >30 тэмдэгттэй байж болно (жиш. "Орлогын дэлгэрэнгүй тайлангийн зүйл"),
        # харин өгөгдлийн мөрийн урт толгойтой тэнцүү бол _expand_tr аль хэдийн colspan-ийг тэгшилсэн тул delta=0.
        col_map: list[tuple[int, tuple[int, int]]] = []
        hdr_row_idx: int = -1
        hdr_len: int = 0
        for ri, r in enumerate(rows[:6]):
            found_cols = [(ci, p) for ci, c in enumerate(r) if (p := _col_period(c)) is not None]
            if not found_cols:
                continue
            # Хэрэв 1 л улирал олдсон бөгөөд мөр нь урт тайлбар текст байвал (жиш. хүснэгтийн гарчиг биш өгүүлбэр) алгасна
            if len(found_cols) == 1 and any(len(c) > 65 for c in r):
                continue
            # Банкны сайт дээрх толгойн бичгийн алдааг засварлах:
            # ж.нь Капитрон id=19099 орлогын хүснэгт ['2026.I', '2026.II', '2026.II'] (III-ийн оронд II давхцсан)
            repaired = []
            for idx_fc, (ci, per) in enumerate(found_cols):
                if idx_fc >= 1 and per == repaired[-1][1]:
                    nxt_p = (per[0], per[1] + 1) if per[1] < 4 else (per[0] + 1, 1)
                    prev_ok = (idx_fc >= 2 and repaired[-1][1] == (
                        (repaired[-2][1][0], repaired[-2][1][1] + 1) if repaired[-2][1][1] < 4 else (repaired[-2][1][0] + 1, 1)
                    ))
                    already_in_post = nxt_p in out
                    not_later = all(p2 != nxt_p for _, p2 in found_cols[idx_fc + 1:])
                    if (prev_ok or already_in_post) and not_later:
                        print(f"  ℹ Капитрон хүснэгтийн толгойн бичгийн алдааг засав: давхцсан {per[0]}Q{per[1]} → {nxt_p[0]}Q{nxt_p[1]}")
                        per = nxt_p
                repaired.append((ci, per))
            col_map = repaired
            hdr_row_idx = ri
            hdr_len = len(r)
            break

        single_period = None
        if not col_map:
            prev = tbl.find_previous(["h1", "h2", "h3", "h4", "h5", "h6", "p", "strong"])
            single_period = _col_period(prev.get_text(" ", strip=True) if prev else "") or detect_period(context)
            if not single_period:
                continue

        seen: set[str] = set()
        for ri, r in enumerate(rows):
            if ri == hdr_row_idx:
                continue
            li = next((i for i, c in enumerate(r) if len(c) > 3 and bot.CYRILLIC_RE.search(c)), None)
            if li is None:
                continue
            label = re.sub(r"\s*\[\(.*?\)\]|\s*\([0-9+\-– ]+\)\s*$", "", r[li]).strip(" .:")
            n = bot.normalize_row_label(label)
            if n in bot.SECTION_HEADER_LABELS or n in seen:
                continue

            if col_map:
                # _expand_tr нь colspan-ийг тэгшилсэн тул len(r) == hdr_len үед delta=0;
                # зөвхөн мөрийн баганын тоо толгойноос зөрсөн үед (жиш. толгой дугаарын баганагүй) шилжүүлнэ.
                delta = len(r) - hdr_len if len(r) != hdr_len else 0
                row_pairs: list[tuple[tuple[int, int], float]] = []
                has_pct = False
                for col_idx, per in col_map:
                    actual_idx = col_idx + delta
                    if actual_idx <= li or actual_idx >= len(r):
                        continue
                    v = _cell_num(r[actual_idx])
                    if v == "pct":
                        has_pct = True
                        break
                    if isinstance(v, float):
                        row_pairs.append((per, v))
                if has_pct or not row_pairs:
                    continue
                seen.add(n)
                for per, v in row_pairs:
                    out.setdefault(per, {}).setdefault(label, v)
            else:
                vals = [_cell_num(c) for c in r[li + 1:]]
                if "pct" in vals:
                    continue
                nums = [v for v in vals if isinstance(v, float)]
                if not nums:
                    continue
                seen.add(n)
                out.setdefault(single_period, {}).setdefault(label, nums[-1])

    for raw in out.values():
        bot.aggregate_npl_categories(raw)
    return out


def posts_table_periods(posts: list[dict]) -> dict[tuple[int, int], dict]:
    """Бүх нийтлэлийн хүснэгтүүд → {(он, улирал): {raw, post_ids, modified}}; ижил улирлыг
    хэд хэдэн нийтлэл агуулбал хамгийн сүүлд засварласных давуу."""
    res: dict[tuple[int, int], dict] = {}
    for p in sorted(posts, key=lambda x: str(x.get("modified") or ""), reverse=True):
        content = (p.get("content") or {}).get("rendered", "") if isinstance(p.get("content"), dict) else str(p.get("content") or "")
        title = re.sub(
            r"<[^>]+>", "",
            html.unescape((p.get("title") or {}).get("rendered", "") if isinstance(p.get("title"), dict) else ""),
        )
        for per, raw in table_periods(content, title).items():
            slot = res.setdefault(per, {"raw": {}, "post_ids": [], "modified": p.get("modified")})
            for k, v in raw.items():
                slot["raw"].setdefault(k, v)
            pid = p.get("id")
            if pid not in slot["post_ids"]:
                slot["post_ids"].append(pid)
    return res


def _raw_table_html(per, raw: dict[str, float], note: str) -> str:
    rows = "".join(f"<tr><td>{html.escape(k)}</td><td>{v:,.2f}</td></tr>" for k, v in raw.items())
    q = {1: "3/31", 2: "6/30", 3: "9/30", 4: "12/31"}[per[1]]
    return (
        f"<!-- {note} -->\n"
        f"<table><tr><td>Балансын зүйл</td><td>{per[0]}.{['', 'I', 'II', 'III', 'IV'][per[1]]}</td></tr>"
        f"{rows}</table>\n<!-- {q}/{per[0]} -->\n"
    )


def parse_html(text: str, period: tuple[int, int] | None = None) -> dict[str, float]:
    per = table_periods(text)
    if not per:
        return {}
    if period is not None:
        return adapt_to_sheet(per[period]) if period in per else {}
    return adapt_to_sheet(per[max(per)])


# ── Pipeline-д зориулсан нэр дэвшигч ──────────────────────────────────────
def fetch_all_posts() -> list[dict]:
    posts = []
    for c in CATEGORIES:
        try:
            posts += fetch_posts(c)
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ Капитрон ангилал {c}: {e}")
    return posts


def candidates_for(min_period, reports_dir: Path, reports: list[dict] | None = None,
                   posts: list[dict] | None = None) -> tuple[tuple | None, list[dict], str]:
    """Сүүлийн улирлын (≥ min_period) тайланг pipeline-ийн нэр дэвшигч болгоно.
    HTML хүснэгт БОЛОН .pdf/.xlsx хавсралт ХОЁУЛАНГ нь шалгаж, илүү шинэ улиралтайг
    (ижил улирал бол хоёуланг нь — pick_best аудитлагдсан/бүрэнийг сонгоно) буцаана."""
    tp: dict[tuple[int, int], dict] = {}
    if reports is None:
        posts = posts if posts is not None else fetch_all_posts()
        tp = {p: s for p, s in posts_table_periods(posts).items() if len(s["raw"]) >= 8}
        # Хэрэв хүснэгт олдсон бол нэмэлт /media HTTP хүсэлтгүйгээр пост доторх хавсралтыг шалгана
        reports = list_reports(posts, with_media=not bool(tp))

    dated_files = [r for r in reports if r["period"] and r["files"]]
    table_top = max(tp) if tp else None
    file_top = max(r["period"] for r in dated_files) if dated_files else None

    tops = [p for p in (table_top, file_top) if p is not None]
    if not tops:
        return None, [], "тайлан олдсонгүй"
    top = max(tops)

    head_parts = []
    if table_top == top:
        slot = tp[top]
        head_parts.append(
            f"{top[0]} оны {top[1]}-р улирал (нийтлэлийн хүснэгт, id {slot['post_ids']}, засварласан {slot['modified']})"
        )
    if file_top == top:
        head_parts.extend(r["title"] for r in dated_files if r["period"] == top)
    heading = " | ".join(head_parts)

    if top < min_period:
        return top, [], heading

    cands: list[dict] = []

    # 1. Нийтлэлийн HTML хүснэгт (энэ top улиралтай тэнцүү бол)
    if table_top == top:
        slot = tp[top]
        raw = adapt_to_sheet(slot["raw"])
        sha = hashlib.sha256(json.dumps(sorted(slot["raw"].items()), ensure_ascii=False).encode()).hexdigest()
        d = reports_dir / f"{top[0]}Q{top[1]}"
        d.mkdir(parents=True, exist_ok=True)
        path = d / f"{TICKER}_{sha[:10]}.html"
        if not path.exists():
            tmp = path.with_suffix(".html.tmp")
            tmp.write_text(
                _raw_table_html(top, slot["raw"], f"{SITE} posts {slot['post_ids']} {slot['modified']}"),
                encoding="utf-8",
            )
            os.replace(tmp, path)
        print(f"  · {path.name}: {len(raw)} шошго (нийтлэлийн хүснэгт)")
        if not any(k in raw for k in ("Хүүгийн орлого", "Татварын дараах ашиг", "Татварын өмнөх ашиг")):
            # Орлогын мөр олдоогүй үед тухайн нийтлэл дотор ямар хүснэгтүүд байгааг оношилно
            from bs4 import BeautifulSoup as _BS
            for p_obj in (posts or []):
                if p_obj.get("id") in slot["post_ids"]:
                    c_html = (p_obj.get("content") or {}).get("rendered", "") if isinstance(p_obj.get("content"), dict) else str(p_obj.get("content") or "")
                    s_dbg = _BS(c_html, "html.parser")
                    tbls = s_dbg.find_all("table")
                    hdrs = [
                        [c.get_text(" ", strip=True)[:30] for c in t.find("tr").find_all(["td", "th"])][:6]
                        for t in tbls if t.find("tr")
                    ]
                    print(f"  ℹ Капитрон id={p_obj.get('id')} дотор {len(tbls)} хүснэгт, эхний мөрүүд: {hdrs}")
        cands.append({
            "url": f"{API}/posts/{slot['post_ids'][0]}",
            "path": path,
            "sha": sha,
            "raw": raw,
            "dates": {top},
            "audited": False,
        })

    # 2. PDF / XLSX хавсралтууд (энэ top улиралтай тэнцүү бол)
    if file_top == top:
        seen_urls: set[str] = set()
        for r in dated_files:
            if r["period"] != top:
                continue
            for url, fper in r["files"].items():
                if url in seen_urls or (fper and fper != top):
                    continue
                seen_urls.add(url)
                try:
                    resp = http_get(url)
                except Exception as e:  # noqa: BLE001
                    print(f"  ⚠ Капитрон файл татсангүй {url}: {e}")
                    continue
                ext = Path(url.split("?")[0]).suffix.lower() or ".pdf"
                sha = hashlib.sha256(resp.content).hexdigest()
                d = reports_dir / f"{top[0]}Q{top[1]}"
                d.mkdir(parents=True, exist_ok=True)
                path = d / f"{TICKER}_{sha[:10]}{ext}"
                if not path.exists():
                    path.write_bytes(resp.content)
                try:
                    raw = parse_file(path)
                except Exception as e:  # noqa: BLE001
                    print(f"  ⚠ Капитрон {path.name} задлагдсангүй: {e}")
                    continue
                if len(raw) < 8:
                    print(f"  ⚠ Капитрон {path.name}: {len(raw)} шошго — скан PDF эсвэл тайлан биш файл байж болзошгүй")
                    continue
                raw = adapt_to_sheet(raw)
                actual_dates = _excel_file_dates(path) if ext in (".xls", ".xlsx") else set()
                dates = actual_dates or {top}
                print(f"  · {path.name}: {len(raw)} шошго ({'аудитлагдсан' if r['audited'] else 'улирлын'})")
                cands.append({
                    "url": url,
                    "path": path,
                    "sha": sha,
                    "raw": raw,
                    "dates": dates,
                    "audited": r["audited"],
                })

    return top, cands, heading


# ── CLI ───────────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--latest", action="store_true")
    ap.add_argument("--out", default="reports")
    ap.add_argument("--dump-json", default=None)
    ap.add_argument("--from-json", default=None)
    a = ap.parse_args()

    posts = None
    if a.from_json:
        posts = json.loads(Path(a.from_json).read_text(encoding="utf-8"))
    if a.dump_json:
        posts = fetch_all_posts()
        Path(a.dump_json).write_text(json.dumps(posts, ensure_ascii=False, indent=1), encoding="utf-8")
        print(f"✓ {len(posts)} нийтлэл -> {a.dump_json}")
    if posts is None:
        posts = fetch_all_posts()
    tp = posts_table_periods(posts)
    print(f"Нийтлэлийн хүснэгтээс олдсон улирал: {len(tp)}")
    for per in sorted(tp):
        r = tp[per]["raw"]
        tot = next((v for k, v in r.items() if re.search(r"нийт хөрөнг|хөрөнгийн дүн", k, re.I)), None)
        print(f"  {per[0]}Q{per[1]}  {len(r):3} шошго  нийт хөрөнгө: {'—' if tot is None else f'{tot:,.2f}'}  (id {tp[per]['post_ids']})")
    reports = list_reports(posts, with_media=False)
    if a.list or not a.latest:
        for r in reports:
            p = f"{r['period'][0]}Q{r['period'][1]}" if r["period"] else "????"
            print(f"{p}  [{r['category']}] {r['date'][:10] if r['date'] else ''}  {r['title'][:70]}"
                  f"{'  (аудит)' if r['audited'] else ''}")
            for f, fp in r["files"].items():
                print(f"        {f}" + ("" if fp in (None, r["period"]) else f"   ← файлын нэрээр {fp}"))
    if a.latest:
        top, cands, heading = candidates_for((0, 0), Path(a.out), posts=posts)
        print(f"\nСүүлийн улирал: {top} — {heading}")
        for c in cands:
            j = c["path"].with_suffix(".labels.json")
            j.write_text(json.dumps(c["raw"], ensure_ascii=False, indent=1), encoding="utf-8")
            print(f"  ✓ {c['path']}  ({len(c['raw'])} шошго) -> {j.name}")


if __name__ == "__main__":
    main()
