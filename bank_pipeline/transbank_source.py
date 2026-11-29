#!/usr/bin/env python3
"""
transbank_source.py — Транс банкны улирлын санхүүгийн тайланг transbank.mn (Next.js)
сайтаас олж, татаж, задална.

Сайт Next.js тул тайлангийн жагсаалт нь хуудасны JSON (pageProps)-д байдаг:
    https://transbank.mn/_next/data/<buildId>/mn/about-us/financial-information/quarterly-financial-statements.json
<buildId> сайт шинэчлэгдэх БҮРТ өөрчлөгддөг тул кодонд хатуу бичихгүй:
    1. HTML хуудсыг татаж <script id="__NEXT_DATA__">-аас pageProps-ийг шууд авна
       (тэнд buildId ч бас бий);
    2. HTML-д pageProps хоосон эсвэл файлгүй бол шинэ buildId-аар _next/data JSON татна;
    3. Аль нь ч болохгүй бол сүүлд мэдэгдэж байсан buildId-г нөөц болгон оролдоно.

pageProps-ийн бүтцээс үл хамааран JSON-ийг рекурсиваар гүйж, .pdf/.xlsx/.xls
файл бүрийг файлын нэр, бүтэцлэгдсэн талбар (year/quarter), ойрын эцэг объектын
текстээр улирлыг тодорхойлно. Excel файл бол доторх бодит огноог шалгана.

    python3 transbank_source.py --list
    python3 transbank_source.py --latest --out reports
    python3 transbank_source.py --dump-json transbank.json
    python3 transbank_source.py --from-json transbank.json --list
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import unquote, urljoin

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import bank_financials_bot as bot  # noqa: E402
import capitron_source as common  # noqa: E402  (detect_period, parse_file — ерөнхий туслахууд)

BANK = "Транс банк"
TICKER = "TRANS"
SITE = "https://transbank.mn"
PATH = "about-us/financial-information/quarterly-financial-statements"
PAGES = [f"{SITE}/mn/{PATH}", f"{SITE}/{PATH}"]
WP_API = f"{SITE}/wp/wp-json/wp/v2"
WP_CAT_PAGES = [
    f"{SITE}/wp/mn/category/{PATH}",
    f"{SITE}/wp/category/{PATH}",
    f"{SITE}/wp/cn/category/{PATH}",
]
KNOWN_BUILD_ID = "BzpLK5GdUFXH15MmVUYUp"        # 2026/11-д ажиглагдсан — зөвхөн нөөц
HEADERS = {
    "accept": "text/html,application/json;q=0.9,*/*;q=0.8",
    "accept-language": "mn,en-US;q=0.9,en;q=0.8",
    "referer": f"{SITE}/{PATH}",
    "user-agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"),
}
FILE_EXT_RE = re.compile(r"\.(pdf|xlsx|xls)(?:$|[?#])", re.I)
NEXT_DATA_RE = re.compile(r'<script[^>]+id=["\']__NEXT_DATA__["\'][^>]*>(.*?)</script>', re.S)


def http_get(url: str, timeout: int = 60, extra: dict | None = None):
    """bot.safe_get ашиглан Retry + SSLError нөөцтэй татна."""
    r = bot.safe_get(url, headers={**HEADERS, **(extra or {})}, timeout=timeout)
    r.raise_for_status()
    return r


# ── pageProps авах ────────────────────────────────────────────────────────
def fetch_page_props() -> tuple[dict, str | None]:
    """(pageProps, buildId). HTML __NEXT_DATA__ эсвэл _next/data JSON-оос файлтай
    pageProps-ийг авна."""
    build_id, last_err = None, None
    fallback_props: tuple[dict, str | None] | None = None

    for url in PAGES:
        try:
            html_text = http_get(url).text
        except Exception as e:  # noqa: BLE001
            last_err = e
            continue
        m = NEXT_DATA_RE.search(html_text)
        if not m:
            continue
        try:
            nd = json.loads(m.group(1))
        except ValueError as e:
            last_err = e
            continue
        build_id = nd.get("buildId") or build_id
        props = (nd.get("props") or {}).get("pageProps") or {}
        if props and _has_files(props):
            return props, build_id
        if props and fallback_props is None:
            fallback_props = (props, build_id)

    tried_bids: list[str] = []
    for bid in (build_id, KNOWN_BUILD_ID):
        if not bid or bid in tried_bids:
            continue
        tried_bids.append(bid)
        for loc in ("mn/", ""):
            url = f"{SITE}/_next/data/{bid}/{loc}{PATH}.json"
            try:
                js = http_get(url, extra={"x-nextjs-data": "1", "accept": "application/json"}).json()
            except Exception as e:  # noqa: BLE001
                last_err = e
                continue
            props = js.get("pageProps", js) if isinstance(js, dict) else {}
            if props and _has_files(props):
                return props, bid
            if props and fallback_props is None:
                fallback_props = (props, bid)

    if fallback_props is not None:
        return fallback_props
    raise RuntimeError(f"Транс банкны pageProps олдсонгүй ({last_err})")


# ── JSON-оос файл + улирал ────────────────────────────────────────────────
def _scalars(d: dict) -> list[str]:
    out = []
    for k, v in d.items():
        if isinstance(v, (str, int, float)) and not isinstance(v, bool):
            sv = str(v)
            if re.match(r"\d{4}-\d{2}-\d{2}T", sv):   # createdAt/updatedAt — улирал биш
                continue
            if not FILE_EXT_RE.search(sv) and len(sv) < 300:
                out.append(f"{k}: {sv}")
    return out


def _explicit_period(d: dict) -> tuple[int, int] | None:
    """{"year": 2026, "quarter": 3} / {"он": 2026, "улирал": "III"} гэх мэт бүтэцлэгдсэн талбар.
    "10", "12", "2026" зэрэг олон оронтой тоог 1/2-р улирал гэж андуурахгүй."""
    y = q = None
    for k, v in d.items():
        if isinstance(v, bool) or v is None:
            continue
        kl = str(k).lower().strip()
        if re.fullmatch(r"(year|он|jil|жил)", kl):
            m_y = re.fullmatch(r"(20\d\d)(?:[-/.]\d{1,2}[-/.]\d{1,2}.*)?", str(v).strip())
            if m_y:
                y = int(m_y.group(1))
        elif re.fullmatch(r"(quarter|season|улирал|uliral|q)", kl):
            s = str(v).strip().lower()
            s_clean = re.sub(r"\s*(?:улирлын|улирал)$", "", s).strip()
            s_clean = re.sub(r"\s*(?:-?р|дугаар|дүгээр)$", "", s_clean).strip()
            if s_clean in common.ROMAN:
                q = common.ROMAN[s_clean]
            else:
                m_q = re.fullmatch(r"q?([1-4])", s_clean)
                if m_q:
                    q = int(m_q.group(1))
    return (y, q) if y and q and 2000 < y < 2100 else None


def _file_url(d: dict) -> str | None:
    """Strapi/CMS-ийн {url: '/uploads/x', ext: '.pdf'} эсвэл mime-тэй объект."""
    url = d.get("url") or d.get("src") or d.get("href")
    if not isinstance(url, str):
        return None
    ext = str(d.get("ext") or "").lower()
    mime = str(d.get("mime") or d.get("mimeType") or "").lower()
    if (FILE_EXT_RE.search(url) or ext in (".pdf", ".xlsx", ".xls")
            or "pdf" in mime or "spreadsheet" in mime or "excel" in mime):
        return url
    return None


def extract_files(props) -> list[dict]:
    """[{url, ctx:[дотроос гадагш текст түвшнүүд], explicit:(он,улирал)|None}]"""
    found: list[dict] = []
    seen: set[str] = set()

    def emit(url, ctx, explicit):
        url = url.strip()
        if not url:
            return
        if url.startswith("//"):
            url = "https:" + url
        elif not url.startswith("http"):
            url = urljoin(SITE + "/", url.lstrip("/"))
        if url in seen:
            return
        seen.add(url)
        found.append({"url": url, "ctx": list(ctx), "explicit": explicit})

    def walk(obj, ctx, explicit):
        if isinstance(obj, dict):
            ctx2 = [" | ".join(_scalars(obj))] + ctx
            exp2 = _explicit_period(obj) or explicit
            u = _file_url(obj)
            if u:
                emit(u, ctx2, exp2)
            for v in obj.values():
                if isinstance(v, str):
                    if FILE_EXT_RE.search(v) and ("/" in v or v.startswith("http")):
                        emit(v, ctx2, exp2)
                    for href in re.findall(r"""href=["']([^"']+\.(?:pdf|xlsx|xls)[^"']*)["']""", v, re.I):
                        emit(href, ctx2, exp2)
                else:
                    walk(v, ctx2, exp2)
        elif isinstance(obj, list):
            for v in obj:
                walk(v, ctx, explicit)

    walk(props, [], None)
    return found


def _extract_html_files(html_text: str, base_url: str = SITE) -> list[dict]:
    """HTML холбоос (<a href>) болон Next.js App Router RSC payload (__next_f)-аас
    .pdf/.xlsx/.xls файлуудыг татаж авна."""
    from bs4 import BeautifulSoup
    found, seen = [], set()

    def add(url: str, ctx_txt: str):
        url = url.strip().replace("\\/", "/")
        if not url:
            return
        if url.startswith("//"):
            url = "https:" + url
        elif not url.startswith("http"):
            url = urljoin(base_url + "/", url.lstrip("/"))
        if url in seen or not FILE_EXT_RE.search(url):
            return
        seen.add(url)
        found.append({"url": url, "ctx": [ctx_txt] if ctx_txt else [], "explicit": None})

    soup = BeautifulSoup(html_text or "", "html.parser")
    for a in soup.find_all("a", href=True):
        href = a.get("href") or ""
        if FILE_EXT_RE.search(href):
            parent_txt = a.parent.get_text(" ", strip=True)[:200] if a.parent else ""
            ctx_txt = (a.get_text(" ", strip=True) + " | " + parent_txt).strip(" |")
            add(href, ctx_txt)
    for m in re.findall(r"""https?://[^\s"'<>\\]+?\.(?:pdf|xlsx|xls)(?:\?[^\s"'<>\\]*)?""", html_text or "", re.I):
        add(m, "")
    for m in re.findall(r"""(?:/wp/wp-content/uploads/|/uploads/)[^\s"'<>\\]+?\.(?:pdf|xlsx|xls)(?:\?[^\s"'<>\\]*)?""", html_text or "", re.I):
        add(m, "")
    return found


def _fetch_wp_fallback_files() -> list[dict]:
    """Next.js pageProps файлгүй үед transbank.mn/wp WordPress REST API болон ангиллын
    хуудаснаас тайлангийн файлуудыг олно."""
    found, seen = [], set()

    def merge_files(items: list[dict]):
        for it in items:
            if it["url"] not in seen:
                seen.add(it["url"])
                found.append(it)

    # 1. WordPress REST API: quarterly-financial-statements ангилал
    try:
        cats = http_get(f"{WP_API}/categories?slug=quarterly-financial-statements&per_page=10", timeout=30).json()
        if isinstance(cats, list):
            for c in cats:
                cid = c.get("id")
                if not cid:
                    continue
                posts = http_get(f"{WP_API}/posts?categories={cid}&per_page=20", timeout=30).json()
                if isinstance(posts, list):
                    for p in posts:
                        title = re.sub(r"<[^>]+>", "", (p.get("title") or {}).get("rendered", ""))
                        content = (p.get("content") or {}).get("rendered", "")
                        for f in _extract_html_files(content, SITE):
                            if title:
                                f["ctx"] = [title] + f["ctx"]
                            merge_files([f])
    except Exception:  # noqa: BLE001
        pass

    # 2. WordPress ангиллын HTML хуудас болон Next.js хуудасны шууд HTML/RSC
    if not found:
        for url in (*WP_CAT_PAGES, *PAGES):
            try:
                html_text = http_get(url, timeout=30).text
            except Exception:  # noqa: BLE001
                continue
            merge_files(_extract_html_files(html_text, SITE))
            if found:
                break
    return found



def _iter_post_dicts(props: dict) -> list[dict]:
    """pageProps доторх posts / subData / detail жагсаалтаас нийтлэлийн объектуудыг цуглуулна."""
    items: list[dict] = []
    for key in ("posts", "subData", "detail", "data", "items"):
        val = props.get(key)
        if isinstance(val, list):
            items.extend(x for x in val if isinstance(x, dict))
        elif isinstance(val, dict):
            for subk in ("data", "nodes", "edges", "items", "posts", "list"):
                sv = val.get(subk)
                if isinstance(sv, list):
                    for x in sv:
                        if isinstance(x, dict):
                            items.append(x.get("node") if isinstance(x.get("node"), dict) else x)
            if any(k in val for k in ("slug", "uri", "link", "url", "content", "acf")):
                items.append(val)
    return items


def _follow_post_items(props: dict, build_id: str | None) -> list[dict]:
    """pageProps.posts нь жагсаалтын мета мэдээлэл (slug/uri/link) агуулсан бол
    эхний 4 нийтлэлийн дэлгэрэнгүй хуудас руу орж .pdf/.xlsx/.xls файлуудыг татна."""
    found, seen = [], set()
    posts = _iter_post_dicts(props)
    if not posts:
        return found

    def merge(items: list[dict], title_ctx: str):
        for it in items:
            if it["url"] in seen:
                continue
            seen.add(it["url"])
            if title_ctx:
                it["ctx"] = [title_ctx] + list(it.get("ctx") or [])
            found.append(it)

    # 1. Эхлээд объект доторх HTML/текстэд файл эсвэл медиа холбоос байгаа эсэхийг шалгана
    for p in posts:
        title = str(p.get("title") or p.get("name") or "")
        for k in ("content", "body", "description", "html", "excerpt"):
            v = p.get(k)
            if isinstance(v, dict):
                v = v.get("rendered") or ""
            if isinstance(v, str) and v:
                merge(_extract_html_files(v, SITE), title)
    if found:
        return found

    # 2. Дэлгэрэнгүй хуудасны URL-ууд руу орж шалгана (хамгийн сүүлийн 4 нийтлэл)
    detail_urls: list[tuple[str, str]] = []
    seen_u: set[str] = set()
    for p in posts[:6]:
        title = str(p.get("title") or p.get("name") or "")
        slug = p.get("slug")
        uri = p.get("uri") or p.get("link") or p.get("url") or p.get("href")
        cand_urls = []
        if isinstance(uri, str) and uri.strip():
            u = uri.strip()
            if not u.startswith("http"):
                u = urljoin(SITE + "/", u.lstrip("/"))
            cand_urls.append(u)
        if isinstance(slug, str) and slug.strip():
            s = slug.strip().strip("/")
            if build_id:
                cand_urls.append(f"{SITE}/_next/data/{build_id}/mn/{PATH}/{s}.json")
                cand_urls.append(f"{SITE}/_next/data/{build_id}/mn/p/{s}.json")
            cand_urls.append(f"{SITE}/mn/{PATH}/{s}")
            cand_urls.append(f"{SITE}/mn/p/{s}")
            cand_urls.append(f"{SITE}/wp/{s}/")
        for u in cand_urls:
            if u not in seen_u:
                seen_u.add(u)
                detail_urls.append((u, title))

    fetched = 0
    for u, title in detail_urls:
        if fetched >= 8 or len(found) >= 6:
            break
        try:
            r = http_get(u, timeout=25)
            fetched += 1
        except Exception:  # noqa: BLE001
            continue
        txt = r.text
        if u.endswith(".json"):
            try:
                js = r.json()
                merge(extract_files(js), title)
            except ValueError:
                pass
        else:
            m = NEXT_DATA_RE.search(txt)
            if m:
                try:
                    nd = json.loads(m.group(1))
                    merge(extract_files((nd.get("props") or {}).get("pageProps") or nd), title)
                except ValueError:
                    pass
            merge(_extract_html_files(txt, SITE), title)
    return found


def _log_props_diagnostic(props: dict) -> None:
    posts = _iter_post_dicts(props)
    if posts:
        p0 = posts[0]
        sample = {k: (str(v)[:60] if not isinstance(v, (dict, list)) else type(v).__name__) for k, v in list(p0.items())[:10]}
        print(f"  ℹ Транс банк posts ({len(posts)} ш), эхний бичлэг: {sample}")
    else:
        summary = {k: (f"list[{len(v)}]" if isinstance(v, list) else f"dict({list(v.keys())[:5]})" if isinstance(v, dict) else str(v)[:40])
                   for k, v in list(props.items())[:8]}
        print(f"  ℹ Транс банк pageProps бүтэц: {summary}")


def list_reports(props: dict | None = None) -> list[dict]:
    """Улирлыг: файлын нэр > бүтэцлэгдсэн explicit (year/quarter) > ойрын эцэг объектын текст
    дарааллаар тодорхойлно. Next.js pageProps хоосон/файлгүй бол /wp/ WordPress нөөцийг шалгана."""
    live = props is None
    files: list[dict] = []
    if live:
        bid = None
        try:
            props, bid = fetch_page_props()
            files = extract_files(props)
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ Транс банк Next.js pageProps: {e} — WordPress нөөц шалгаж байна")
            props = {}
        if not files and isinstance(props, dict):
            files = _follow_post_items(props, bid)
        if not files:
            files = _fetch_wp_fallback_files()
            if not files and isinstance(props, dict):
                _log_props_diagnostic(props)
    else:
        files = extract_files(props)

    out = []
    for f in files:
        name = unquote(Path(f["url"].split("?")[0]).name)
        period = common.detect_period(name) or f["explicit"]
        if not period:
            for level in f["ctx"]:                    # хамгийн ойрын эцгээс эхэлнэ
                period = common.detect_period(level)
                if period:
                    break
        title = next((lvl for lvl in f["ctx"] if lvl), name)[:120]
        out.append({
            "url": f["url"],
            "name": name,
            "period": period,
            "title": title,
            "audited": bool(re.search(r"аудит|audit", " ".join(f["ctx"][:2]) + " " + name, re.I)),
        })
    out.sort(key=lambda r: r["period"] or (0, 0), reverse=True)
    return out

def _has_files(props) -> bool:
    return bool(extract_files(props))


parse_file = common.parse_file


def adapt_to_sheet(raw: dict[str, float]) -> dict[str, float]:
    """Транс банкны sheet стандарт маягтын нэртэй тул нэмэлт нэгтгэл хэрэггүй."""
    return raw


def candidates_for(min_period, reports_dir: Path, reports: list[dict] | None = None):
    reports = reports if reports is not None else list_reports()
    dated = [r for r in reports if r["period"]]
    if not dated:
        return None, [], "тайлан олдсонгүй"
    top = max(r["period"] for r in dated)
    heading = " | ".join(sorted({r["name"] for r in dated if r["period"] == top}))
    if top < min_period:
        return top, [], heading
    cands = []
    seen_urls: set[str] = set()
    for r in dated:
        if r["period"] != top or r["url"] in seen_urls:
            continue
        seen_urls.add(r["url"])
        try:
            resp = http_get(r["url"])
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ Транс банк файл татсангүй {r['url']}: {e}")
            continue
        ext = Path(r["url"].split("?")[0]).suffix.lower()
        if ext not in (".pdf", ".xlsx", ".xls"):
            ext = ".pdf" if resp.content[:4] == b"%PDF" else ".xlsx"
        sha = hashlib.sha256(resp.content).hexdigest()
        d = reports_dir / f"{top[0]}Q{top[1]}"
        d.mkdir(parents=True, exist_ok=True)
        path = d / f"{TICKER}_{sha[:10]}{ext}"
        if not path.exists():
            tmp = path.with_suffix(ext + ".tmp")
            tmp.write_bytes(resp.content)
            os.replace(tmp, path)
        try:
            raw = adapt_to_sheet(common.parse_file(path))
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ Транс банк {path.name} задлагдсангүй: {e}")
            continue
        if len(raw) < 8:
            print(f"  ⚠ Транс банк {path.name}: {len(raw)} шошго — скан PDF эсвэл тайлан биш файл байж болзошгүй")
            continue
        actual_dates = common._excel_file_dates(path) if ext in (".xls", ".xlsx") else set()
        dates = actual_dates or {top}
        print(f"  · {path.name}: {len(raw)} шошго ({r['name']})")
        cands.append({
            "url": r["url"],
            "path": path,
            "sha": sha,
            "raw": raw,
            "dates": dates,
            "audited": r["audited"],
        })
    return top, cands, heading


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--latest", action="store_true")
    ap.add_argument("--out", default="reports")
    ap.add_argument("--dump-json", default=None)
    ap.add_argument("--from-json", default=None)
    a = ap.parse_args()
    if a.from_json:
        props = json.loads(Path(a.from_json).read_text(encoding="utf-8"))
    else:
        props, bid = fetch_page_props()
        print(f"buildId: {bid}")
    if a.dump_json:
        Path(a.dump_json).write_text(json.dumps(props, ensure_ascii=False, indent=1), encoding="utf-8")
        print(f"✓ pageProps -> {a.dump_json}")
    reports = list_reports(props)
    if a.list or not a.latest:
        for r in reports:
            p = f"{r['period'][0]}Q{r['period'][1]}" if r["period"] else "????"
            print(f"{p}  {r['name'][:60]:60}  {r['title'][:60]}")
            print(f"        {r['url']}")
    if a.latest:
        top, cands, heading = candidates_for((0, 0), Path(a.out), reports)
        print(f"\nСүүлийн улирал: {top} — {heading}")
        for c in cands:
            j = c["path"].with_suffix(".labels.json")
            j.write_text(json.dumps(c["raw"], ensure_ascii=False, indent=1), encoding="utf-8")
            print(f"  ✓ {c['path']} ({len(c['raw'])} шошго) -> {j.name}")


if __name__ == "__main__":
    main()
