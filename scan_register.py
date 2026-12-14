"""One-off scan of the developer price register on dane.gov.pl.

Finds every developer price dataset, downloads each one's latest daily file,
keeps the flats located in Wrocław and writes three CSV files:

  wroclaw_flats.csv       every Wrocław flat found, one row per flat
  wroclaw_developers.csv  one row per developer/investment, with counts
  scan_log.csv            what happened with each dataset (ok, skipped, error)

Usage:
  python scan_register.py --out results/           # full scan
  python scan_register.py --out results/ --limit 50   # quick test on 50 datasets

Only reads public data. Needs: openpyxl (and xlrd for old .xls files).
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta

API = "https://api.dane.gov.pl/1.4"
USER_AGENT = "wroclaw-apartment-scan/0.1 (personal, non-commercial)"
TIMEOUT = 60


# --------------------------------------------------------------------------- http

def get(url: str, retries: int = 3) -> bytes:
    last = None
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
                return r.read()
        except Exception as e:  # network errors, 5xx
            last = e
            time.sleep(2 * (attempt + 1))
    raise last


def get_json(url: str) -> dict:
    return json.loads(get(url))


# --------------------------------------------------------------------------- register

def list_datasets(limit: int | None) -> list[dict]:
    """All datasets tagged 'Deweloper' (the tag the price-reporting template uses)."""
    out, page = [], 1
    while True:
        d = get_json(f"{API}/datasets?keyword=Deweloper&per_page=100&page={page}&sort=id")
        for x in d["data"]:
            out.append({"id": x["id"], "title": x["attributes"]["title"],
                        "url": x["attributes"].get("url") or ""})
        if not d["data"] or (limit and len(out) >= limit):
            break
        page += 1
    return out[:limit] if limit else out


def latest_resource(dataset_id: str) -> dict | None:
    d = get_json(f"{API}/datasets/{dataset_id}/resources?per_page=1&sort=-created")
    if not d["data"]:
        return None
    a = d["data"][0]["attributes"]
    return {"id": d["data"][0]["id"], "format": (a.get("format") or "").lower(),
            "date": a.get("data_date") or (a.get("created") or "")[:10],
            "download_url": a.get("download_url"), "link": a.get("link")}


# --------------------------------------------------------------------------- file parsing

def norm(s) -> str:
    """Lowercase, strip Polish diacritics and punctuation: 'Cena m²' -> 'cena m2'."""
    s = str(s or "").replace("ł", "l").replace("Ł", "L").replace("²", "2")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def read_table(blob: bytes) -> list[list]:
    """Return rows (first row = header) from CSV, XLSX, XLS or XML bytes."""
    head = blob[:8]
    if head.startswith(b"PK"):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(blob), read_only=True, data_only=True)
        best = max(wb.worksheets, key=lambda ws: ws.max_row or 0)
        return [list(r) for r in best.iter_rows(values_only=True)]
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        import xlrd
        book = xlrd.open_workbook(file_contents=blob)
        sh = max(book.sheets(), key=lambda s: s.nrows)
        return [sh.row_values(i) for i in range(sh.nrows)]
    text = None
    for enc in ("utf-8-sig", "cp1250", "latin-1"):
        try:
            text = blob.decode(enc)
            break
        except UnicodeDecodeError:
            pass
    if text.lstrip().startswith("<"):
        return read_xml(text)
    sample = text[:5000]
    delim = max([";", ",", "\t", "|"], key=sample.count)
    return list(csv.reader(io.StringIO(text), delimiter=delim))


def read_xml(text: str) -> list[list]:
    """Flatten the most repeated record element into a table."""
    root = ET.fromstring(text.encode("utf-8"))
    strip = lambda t: t.split("}", 1)[-1]
    counts = Counter()
    for el in root.iter():
        if len(el) and all(len(c) == 0 for c in el):
            counts[strip(el.tag)] += 1
    if not counts:
        return []
    tag = counts.most_common(1)[0][0]
    records = [{strip(c.tag): (c.text or "").strip() for c in el}
               for el in root.iter() if strip(el.tag) == tag]
    cols = list(dict.fromkeys(k for r in records for k in r))
    return [cols] + [[r.get(c, "") for c in cols] for r in records]


def find_header(rows: list[list]) -> int:
    """Index of the header row: the first row mentioning both 'cena' and 'lokal'/'miejscow'."""
    for i, r in enumerate(rows[:15]):
        joined = " ".join(norm(c) for c in r)
        if "cena" in joined and ("lokal" in joined or "miejscow" in joined):
            return i
    return 0


def pick(headers: list[str], must: list[str], avoid: list[str] = ()) -> int | None:
    for i, h in enumerate(headers):
        if all(m in h for m in must) and not any(a in h for a in avoid):
            return i
    return None


def first(*idx):
    """First column index that was found (index 0 is a valid column)."""
    return next((i for i in idx if i is not None), None)


def map_columns(header: list) -> dict:
    h = [norm(c) for c in header]
    side = ["pomieszcz", "przynalez", "postoj", "garaz", "komork"]
    cols = {
        "city": first(pick(h, ["lokalizacja", "miejscow"]), pick(h, ["miejscow"], ["siedzib", "sprzedaz"])),
        "street": first(pick(h, ["lokalizacja", "ulica"]), pick(h, ["ulica"], ["siedzib", "sprzedaz"])),
        "building_no": pick(h, ["lokalizacja", "nr nieruchom"]),
        "unit": first(pick(h, ["nr lokalu"]), pick(h, ["numer lokalu"]), pick(h, ["oznaczenie lokalu"])),
        "type": first(pick(h, ["rodzaj nieruchom"]), pick(h, ["rodzaj lokalu"])),
        "price_m2": first(pick(h, ["cena", "m 2"], side), pick(h, ["cena", "m2"], side), pick(h, ["cena", "metr"], side)),
        "price_total": first(pick(h, ["cena", "produktu"], side),
                             pick(h, ["cena", "lokalu"], side + ["m 2", "m2", "data"]),
                             pick(h, ["cena", "calkowit"], side)),
        "area": first(pick(h, ["powierzchni", "uzytkow"], ["cena"]), pick(h, ["powierzchnia"], ["cena"])),
        "rooms": first(pick(h, ["pokoi"]), pick(h, ["pokoje"])),
        "developer": pick(h, ["nazwa dewelopera"]),
        "website": pick(h, ["strony internetowej dewelopera"]),
        "prospectus": pick(h, ["prospekt"]),
    }
    return {k: v for k, v in cols.items() if v is not None}


def to_number(v) -> float | None:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def is_wroclaw(city) -> bool:
    c = norm(city)
    c = re.sub(r"^(m|miasto|gmina|gm)\s+", "", c)
    return c == "wroclaw" or c.startswith("wroclaw ")


def extract_flats(rows: list[list]) -> tuple[list[dict], str]:
    if not rows:
        return [], "empty file"
    hi = find_header(rows)
    cols = map_columns(rows[hi])
    if "city" not in cols:
        return [], "no city column"
    if "price_m2" not in cols and "price_total" not in cols:
        return [], "no price columns"
    val = lambda r, k: (r[cols[k]] if k in cols and cols[k] < len(r) else None)
    flats, seen = [], set()
    for r in rows[hi + 1:]:
        if not r or not is_wroclaw(val(r, "city")):
            continue
        kind = norm(val(r, "type"))
        if kind and "dom" in kind and "lokal" not in kind:
            continue  # houses
        unit = str(val(r, "unit") or "").strip()
        key = (unit, str(val(r, "street")))
        if unit and key in seen:
            continue  # same flat repeated once per parking space / storage row
        seen.add(key)
        pm2, total, area = to_number(val(r, "price_m2")), to_number(val(r, "price_total")), to_number(val(r, "area"))
        if area is None and pm2 and total and pm2 > 1000:
            area = round(total / pm2, 2)
        if pm2 is None and total and area:
            pm2 = round(total / area)
        flats.append({
            "developer": str(val(r, "developer") or "").strip(),
            "street": " ".join(str(x).strip() for x in (val(r, "street"), val(r, "building_no")) if x not in (None, "")),
            "unit": unit,
            "area_m2": area,
            "price_m2": pm2,
            "price_total": total,
            "rooms": to_number(val(r, "rooms")),
            "website": str(val(r, "website") or "").strip(),
            "prospectus": str(val(r, "prospectus") or "").strip(),
        })
    return flats, "ok"


# --------------------------------------------------------------------------- scan

def scan_one(ds: dict, max_age_days: int) -> tuple[dict, list[dict]]:
    log = {"dataset_id": ds["id"], "title": ds["title"], "file_date": "", "format": "", "host": "",
           "status": "", "wroclaw_flats": 0}
    try:
        res = latest_resource(ds["id"])
        if not res or not res["download_url"]:
            log["status"] = "no files"
            return log, []
        log.update(file_date=res["date"], format=res["format"],
                   host=urllib.parse.urlsplit(res["link"] or res["download_url"]).hostname or "")
        try:
            if date.fromisoformat(res["date"]) < date.today() - timedelta(days=max_age_days):
                log["status"] = f"stale (older than {max_age_days} days)"
                return log, []
        except ValueError:
            pass
        flats, status = extract_flats(read_table(get(res["download_url"])))
        for f in flats:
            f.update(dataset_id=ds["id"], dataset_title=ds["title"], file_date=res["date"],
                     source=f"https://dane.gov.pl/pl/dataset/{ds['id']}")
        log["status"], log["wroclaw_flats"] = status, len(flats)
        return log, flats
    except Exception as e:
        log["status"] = f"error: {type(e).__name__}: {str(e)[:120]}"
        return log, []


def write_csv(path: str, rows: list[dict], fields: list[str]) -> None:
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="results")
    ap.add_argument("--limit", type=int, help="only scan this many datasets (for testing)")
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--max-age-days", type=int, default=14, help="skip files older than this")
    ap.add_argument("--max-price", type=float, default=1_100_000)
    ap.add_argument("--min-area", type=float, default=70)
    args = ap.parse_args()

    import os
    os.makedirs(args.out, exist_ok=True)
    datasets = list_datasets(args.limit)
    print(f"{len(datasets)} developer datasets to check", flush=True)

    logs, flats = [], []
    with ThreadPoolExecutor(args.workers) as pool:
        futures = [pool.submit(scan_one, ds, args.max_age_days) for ds in datasets]
        for n, fut in enumerate(as_completed(futures), 1):
            log, found = fut.result()
            logs.append(log)
            flats.extend(found)
            if n % 250 == 0:
                print(f"  {n}/{len(datasets)} checked, {len(flats)} Wrocław flats so far", flush=True)

    for f in flats:
        f["matches_budget_and_size"] = bool(
            f["price_total"] and f["area_m2"] and f["price_total"] <= args.max_price and f["area_m2"] >= args.min_area)

    flat_fields = ["developer", "dataset_title", "street", "unit", "area_m2", "rooms", "price_total", "price_m2",
                   "matches_budget_and_size", "file_date", "website", "prospectus", "source", "dataset_id"]
    write_csv(f"{args.out}/wroclaw_flats.csv", sorted(flats, key=lambda f: f["price_m2"] or 1e9), flat_fields)

    groups = defaultdict(list)
    for f in flats:
        groups[(f["developer"] or f["dataset_title"], f["dataset_id"])].append(f)
    summary = []
    for (name, ds_id), fs in groups.items():
        m = [f for f in fs if f["matches_budget_and_size"]]
        pm2 = sorted(f["price_m2"] for f in fs if f["price_m2"])
        summary.append({"developer": name, "dataset_id": ds_id, "streets": "; ".join(sorted({f["street"] for f in fs}))[:300],
                        "flats": len(fs), "matching_flats": len(m),
                        "cheapest_price_m2": pm2[0] if pm2 else "", "median_price_m2": pm2[len(pm2) // 2] if pm2 else "",
                        "website": next((f["website"] for f in fs if f["website"]), ""), "file_date": fs[0]["file_date"]})
    summary.sort(key=lambda s: -s["matching_flats"])
    write_csv(f"{args.out}/wroclaw_developers.csv", summary, list(summary[0].keys()) if summary else ["developer"])
    write_csv(f"{args.out}/scan_log.csv", logs, list(logs[0].keys()) if logs else ["dataset_id"])

    status = Counter(l["status"].split(":")[0] for l in logs)
    matching = sum(f["matches_budget_and_size"] for f in flats)
    print(f"\nDatasets: {dict(status)}")
    print(f"Wrocław flats: {len(flats)} from {len(summary)} developer datasets; "
          f"{matching} within {args.max_price:,.0f} zł and at least {args.min_area:g} m²")
    return 0


if __name__ == "__main__":
    sys.exit(main())
