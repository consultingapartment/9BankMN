#!/usr/bin/env python3
"""
build_site.py — data/price_data.json болон data/fundamentals.json-ыг
template/dashboard_template.html дотор шингээж, docs/index.html
(GitHub Pages-ийн эх файл) болгож атом бичилтээр үүсгэнэ.

Ажиллуулах:
    python3 scripts/build_site.py
    python3 scripts/build_site.py --template ... --prices ... --fundamentals ... --out ...
"""
from __future__ import annotations

import argparse
import json
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_FILE = REPO_ROOT / "template" / "dashboard_template.html"
PRICE_FILE = REPO_ROOT / "data" / "price_data.json"
FUND_FILE = REPO_ROOT / "data" / "fundamentals.json"
OUTPUT_FILE = REPO_ROOT / "docs" / "index.html"

REQUIRED_PRICE_COLS = ("date", "open", "high", "low", "close", "volume")
REQUIRED_FUND_KEYS = ("eps", "bvps", "shares")
PLACEHOLDERS = ("/*__PRICE_JSON__*/", "/*__FUND_JSON__*/", "<!--LAST_UPDATED-->")


def _validate_price_data(data: object) -> dict:
    if not isinstance(data, dict) or not data:
        raise ValueError("price_data.json хоосон эсвэл dict биш байна")
    for bank, series in data.items():
        if not isinstance(series, dict):
            raise ValueError(f"price_data.json[{bank!r}]: dict биш байна")
        lengths = set()
        for col in REQUIRED_PRICE_COLS:
            vals = series.get(col)
            if not isinstance(vals, list) or not vals:
                raise ValueError(f"price_data.json[{bank!r}].{col} хоосон эсвэл list биш байна")
            lengths.add(len(vals))
        if len(lengths) != 1:
            raise ValueError(f"price_data.json[{bank!r}]: багануудын урт зөрүүтэй байна ({lengths})")
    return data


def _validate_fundamentals(data: object) -> dict:
    if not isinstance(data, dict) or not data:
        raise ValueError("fundamentals.json хоосон эсвэл dict биш байна")
    for bank, rec in data.items():
        if not isinstance(rec, dict):
            raise ValueError(f"fundamentals.json[{bank!r}]: dict биш байна")
        for key in REQUIRED_FUND_KEYS:
            v = rec.get(key)
            if v is None or isinstance(v, bool) or not isinstance(v, (int, float)):
                raise ValueError(f"fundamentals.json[{bank!r}].{key} буруу утгатай: {v!r}")
    return data


def _safe_script_json(obj: object) -> str:
    """<script> дотор аюулгүй суулгах нягт JSON (</script>, U+2028/U+2029 хамгаалалттай)."""
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    return (raw.replace("</", "<\\/")
               .replace("\u2028", "\\u2028")
               .replace("\u2029", "\\u2029"))


def build(template_path: Path = TEMPLATE_FILE,
          price_path: Path = PRICE_FILE,
          fund_path: Path = FUND_FILE,
          output_path: Path = OUTPUT_FILE) -> Path:
    html = Path(template_path).read_text(encoding="utf-8")
    for ph in PLACEHOLDERS:
        if ph not in html:
            raise ValueError(f"Template дотор '{ph}' тэмдэглэгээ олдсонгүй: {template_path}")

    price_data = _validate_price_data(json.loads(Path(price_path).read_text(encoding="utf-8")))
    fund_data = _validate_fundamentals(json.loads(Path(fund_path).read_text(encoding="utf-8")))

    html = html.replace("/*__PRICE_JSON__*/", _safe_script_json(price_data), 1)
    html = html.replace("/*__FUND_JSON__*/", _safe_script_json(fund_data), 1)

    now_utc = datetime.now(timezone.utc)
    now_ub = now_utc + timedelta(hours=8)
    stamp = f"{now_ub.strftime('%Y-%m-%d %H:%M')} УБ ({now_utc.strftime('%H:%M')} UTC)"
    html = html.replace("<!--LAST_UPDATED-->", stamp)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_suffix(out.suffix + ".tmp")
    tmp.write_text(html, encoding="utf-8")
    os.replace(tmp, out)
    print(f"✓ {out} бичигдлээ ({out.stat().st_size // 1024} KB), огноо тэмдэглэл: {stamp}")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=str(TEMPLATE_FILE))
    ap.add_argument("--prices", default=str(PRICE_FILE))
    ap.add_argument("--fundamentals", default=str(FUND_FILE))
    ap.add_argument("--out", default=str(OUTPUT_FILE))
    a = ap.parse_args()
    build(Path(a.template), Path(a.prices), Path(a.fundamentals), Path(a.out))


if __name__ == "__main__":
    main()
