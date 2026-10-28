#!/usr/bin/env python
"""
Batch website contact scraper for large CSV/XLSX inputs.

- Streams huge CSVs in batches (no need to fit the file in RAM)
- Resume is ON by default: already-scraped rows are skipped
- Each result is appended to the output CSV live (Ctrl+C safe)
- Accepts headerless input files (assumes standard 14-column layout)

Usage:
  py newenrich.py --input Web_domain_null_8m.csv --out enriched_8m_fast.csv ^
      --no-browser --workers 30 --limit 20000
  py newenrich.py --input Web_domain_null_8m.csv --out enriched_8m_fast.csv ^
      --no-browser --workers 30 --limit 30000        <- continues from 20000
"""

import argparse
import csv
import os
import random
import re
import sys
import threading
import time
import traceback
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed

import openpyxl
import requests

from scrape_contacts import Result, RendererPool, UA, norm_site, scrape_company

warnings.filterwarnings("ignore")

# some scraped cells (social_links etc.) can exceed csv's default 128KB cap
csv.field_size_limit(10_000_000)

OUT_COLS = [
    "COMPANY_NAME", "ADDRESS_1", "ADDRESS_2", "CITY", "STATE", "ZIPCODE",
    "country", "DUNS_NUMBER", "company_url", "phone_no", "email",
    "matched_score", "webemail", "scraped_date", "website_phone_no",
    "social_links", "Status",
]

# assumed layout when the input has no recognizable header
FALLBACK_HEADER = [
    "Web Domain", "COMPANY_NAME", "ADDRESS_1", "ADDRESS_2", "CITY", "STATE",
    "ZIPCODE", "country", "DUNS_NUMBER", "company_url", "phone_no", "email",
    "matched_score", "scraped_date",
]

BAD_STATUSES = {"NO DATA", "UNREACHABLE", "NO WEBSITE"}
BATCH = 50000  # rows held in memory at once for CSV inputs

# XML 1.0 forbids these control chars; scraped pages sometimes contain them
ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f]")


def cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def map_columns(raw_header):
    header_l = [h.lower() for h in raw_header]

    def find(*keys):
        for k in keys:
            for i, h in enumerate(header_l):
                if k in h:
                    return i
        return None

    idx = {
        "company": find("company_name", "company name", "company"),
        "url": find("company_url", "website", "url", "web domain"),
        "country": find("country"),
    }
    # header not recognizable -> headerless file, use fallback layout
    if idx["company"] is None and idx["url"] is None:
        return FALLBACK_HEADER, {
            "company": 1, "url": 9, "country": 7,
        }, True
    return raw_header, idx, False


def row_to_item(r, idx, line_no):
    def g(i):
        return cell(r[i]) if i is not None and i < len(r) else ""
    company, url = g(idx["company"]), g(idx["url"])
    if not company and not url:
        return None
    return {
        "raw": [cell(c) for c in r],
        "company": company,
        "site": norm_site(url) or url,
        "line": line_no,
    }


def read_xlsx_items(path, start, limit):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    first = next(rows_iter, None)
    wb.close()
    # reopen for a clean pass (read_only sheets can't be re-iterated safely)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    next(rows_iter, None)  # skip header
    raw_header = [cell(c) for c in (first or [])]
    header, idx, headerless = map_columns(raw_header)
    items = []
    for n, r in enumerate(rows_iter, start=2):
        if start and n - 2 < start:
            continue
        it = row_to_item(list(r), idx, n)
        if it:
            items.append(it)
        if limit and len(items) >= limit:
            break
    wb.close()
    return items, header, idx, headerless


def iter_csv_items(path, start, limit, keep=None):
    """Yield items from a possibly huge CSV without loading it all.

    `limit` counts only rows that pass `keep` (i.e. not-yet-scraped rows),
    so re-running with the same --limit always advances through the file.
    """
    f = open(path, newline="", encoding="utf-8-sig", errors="replace")
    reader = csv.reader(f)
    first = next(reader, None)
    if first is None:
        f.close()
        raise SystemExit("Empty input file")
    raw_header = [cell(c) for c in first]
    header, idx, headerless = map_columns(raw_header)
    line = 1
    emitted = 0
    skipped = 0
    try:
        for r in reader:
            line += 1
            if skipped < start:
                skipped += 1
                continue
            it = row_to_item(r, idx, line)
            if not it:
                continue
            if keep is not None and not keep(it):
                continue
            emitted += 1
            yield it
            if limit and emitted >= limit:
                break
    finally:
        f.close()


def social_join(res, sep=" | "):
    parts = []
    for urls in res.socials.values():
        parts.extend(urls)
    return sep.join(parts)


def result_to_row(item, res, header, sep=" | "):
    raw = item["raw"]
    row = {h: raw[i] if i < len(raw) else "" for i, h in enumerate(header)}
    row["COMPANY_NAME"] = item["company"]
    row["company_url"] = item["site"]
    # cap scraped cells - one junk value can otherwise balloon to MBs
    def cap(s, n=2000):
        return s if len(s) <= n else s[:n] + " ..."
    row["webemail"] = cap(sep.join(res.emails))
    row["website_phone_no"] = cap(sep.join(res.phones))
    row["social_links"] = cap(social_join(res, sep), 4000)
    row["scraped_date"] = time.strftime("%Y-%m-%d")
    row["Status"] = res.status
    return [ILLEGAL_XML_RE.sub("", row.get(c, "") or "") for c in OUT_COLS]


def key_of_item(it, raw_header):
    rh = [h.lower() for h in raw_header]
    raw = it["raw"]

    def get(name):
        try:
            i = rh.index(name)
        except ValueError:
            return ""
        return raw[i] if i < len(raw) else ""

    return (get("city"), get("duns_number"), it["site"], get("address_1"))


def load_done(csv_path):
    """Existing output CSV -> {identity_key: status}."""
    done = {}
    if not os.path.exists(csv_path) or os.path.getsize(csv_path) == 0:
        return done
    with open(csv_path, newline="", encoding="utf-8-sig", errors="replace") as f:
        reader = csv.reader(f)
        h = next(reader, None)
        if not h or "ADDRESS_1" not in h or "company_url" not in h:
            print(f"[w] {csv_path} header mismatch - cannot resume from it.")
            print(f"    use a different --out file, or delete it to start fresh.")
            return done
        cols = h  # use actual column order of the existing file
        for rec in reader:
            if not rec:
                continue
            d = dict(zip(cols, rec))
            key = (d.get("CITY", ""), d.get("DUNS_NUMBER", ""),
                   d.get("company_url", ""), d.get("ADDRESS_1", ""))
            done[key] = d.get("Status", "")
    return done


def write_xlsx_from_csv(csv_path, xlsx_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scraped"
    n = 0
    with open(csv_path, newline="", encoding="utf-8-sig", errors="replace") as f:
        reader = csv.reader(f)
        for rec in reader:
            if rec:
                ws.append([ILLEGAL_XML_RE.sub("", c) if isinstance(c, str) else c
                           for c in rec])
                n += 1
    widths = [34, 28, 24, 18, 14, 12, 10, 14, 32, 16, 24, 8, 40, 12, 40, 50, 14]
    for i, wd in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = wd
    ws.freeze_panes = "A2"
    if n > 1:
        ws.auto_filter.ref = ws.dimensions
    wb.save(xlsx_path)
    return n - 1  # minus header


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", help="input CSV/XLSX to scrape")
    ap.add_argument("--out", required=True,
                    help="output CSV path (.xlsx is written next to it)")
    ap.add_argument("--workers", type=int, default=20)
    ap.add_argument("--pages", type=int, default=3)
    ap.add_argument("--timeout", type=float, default=10.0)
    ap.add_argument("--max-secs", type=float, default=60.0)
    ap.add_argument("--no-js", "--no-browser", dest="js", action="store_false",
                    default=True, help="disable headless-browser fallback")
    ap.add_argument("--js-limit", type=int, default=3)
    ap.add_argument("--guess", dest="guess", action="store_true", default=True)
    ap.add_argument("--no-guess", dest="guess", action="store_false")
    ap.add_argument("--renderers", type=int, default=6)
    ap.add_argument("--start", type=int, default=0,
                    help="absolute skip: ignore the first N input rows")
    ap.add_argument("--limit", type=int, default=0,
                    help="process up to N not-yet-scraped rows "
                         "(already-done rows are skipped and do NOT count)")
    ap.add_argument("--retry-failed", action="store_true",
                    help="re-scrape rows whose Status was "
                         "NO DATA / UNREACHABLE / NO WEBSITE / ERROR")
    ap.add_argument("--no-resume", dest="resume", action="store_false",
                    default=True,
                    help="overwrite the output CSV instead of continuing")
    ap.add_argument("--no-xlsx", dest="xlsx", action="store_false", default=True,
                    help="skip building the xlsx at the end")
    ap.add_argument("--build-xlsx", action="store_true",
                    help="don't scrape - just rebuild the xlsx from --out csv")
    args = ap.parse_args()

    if args.build_xlsx:
        cp = os.path.realpath(os.path.splitext(args.out)[0] + ".csv")
        if not os.path.exists(cp):
            raise SystemExit(f"CSV not found: {cp}")
        print(f"[i] rebuilding xlsx from {cp} ...", flush=True)
        n = write_xlsx_from_csv(cp, os.path.splitext(args.out)[0] + ".xlsx")
        print(f"[out] {os.path.splitext(args.out)[0] + '.xlsx'}  ({n} rows)")
        raise SystemExit(0)

    if not args.input:
        raise SystemExit("--input is required (unless --build-xlsx)")
    if not os.path.exists(args.input):
        raise SystemExit(f"Input file not found: {args.input}")

    in_real = os.path.realpath(args.input)
    out_real = os.path.realpath(os.path.splitext(args.out)[0] + ".csv")
    if in_real == out_real:
        raise SystemExit(
            "ERROR: --input and --out point to the same file.\n"
            "       That would overwrite your source data.\n"
            f"       use e.g.  --out {os.path.basename(args.input)}.scraped.csv")

    sys.unraisablehook = lambda u: None
    csv_path = out_real

    done = {}
    mode = "w"
    if args.resume:
        done = load_done(csv_path)
        if os.path.exists(csv_path) and not done and os.path.getsize(csv_path) > 0:
            # header mismatch already warned; refuse to mix formats
            raise SystemExit("Use a different --out file or delete the old one.")
        mode = "a" if done else "w"

    csv_file = open(csv_path, mode, newline="", encoding="utf-8-sig")
    csv_w = csv.writer(csv_file)
    if mode == "w":
        csv_w.writerow(OUT_COLS)
        csv_file.flush()

    print(f"[i] input : {args.input}")
    print(f"[i] output: {csv_path}  (each row is appended live)")
    print(f"[i] resume: {'on' if args.resume else 'off'}"
          f"{f' - {len(done)} rows already done' if done else ''}")
    print(f"[i] workers={args.workers} pages={args.pages} "
          f"timeout={args.timeout}s max_secs={args.max_secs}")

    _tls = threading.local()

    def get_session():
        s = getattr(_tls, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update({"User-Agent": UA})
            _tls.session = s
        return s

    pool = RendererPool(args.renderers)
    t0 = time.time()
    stats = {"done": 0, "ok": 0, "skipped": 0, "written": 0}
    lock = threading.Lock()

    def job(url, company):
        try:
            # gentle jitter: never fire all workers at the exact same instant
            time.sleep(random.uniform(0.05, 0.6))
            return url, scrape_company(company, url, "", args, get_session(), pool)
        except Exception as ex:
            traceback.print_exc()
            return url, Result(company=company, website=url or "",
                               status=f"ERROR: {type(ex).__name__}: {ex}")

    def process_batch(batch, header):
        site_rows = {}
        for it in batch:
            site_rows.setdefault(it["site"], []).append(it)
        if not site_rows:
            return
        sites = {s: rs[0]["company"] for s, rs in site_rows.items()}
        print(f"  [batch] {sum(len(v) for v in site_rows.values())} rows | "
              f"{len(sites)} unique sites to scrape", flush=True)

        def on_result(url, res):
            with lock:
                if args.retry_failed:
                    for it in site_rows.get(url, []):
                        done.pop(key_of_item(it, header), None)
                for it in site_rows.get(url, []):
                    row = result_to_row(it, res, header)
                    csv_w.writerow(row)
                    done[key_of_item(it, header)] = res.status
                    stats["written"] += 1
                csv_file.flush()
                stats["done"] += 1
                if res.status == "OK":
                    stats["ok"] += 1
                print(f"  [{stats['done']}] {res.status} | {res.company[:40]}",
                      flush=True)

        with ThreadPoolExecutor(max_workers=args.workers) as p:
            futs = [p.submit(job, url, company) for url, company in sites.items()]
            for fut in as_completed(futs):
                url, res = fut.result()
                on_result(url, res)

    try:
        if args.input.lower().endswith(".csv"):
            header = header_for_batch(args.input)
            print(f"[i] header: {header[:3]}... ({'headerless - fallback layout' if header == FALLBACK_HEADER else 'detected'})")

            def keep(it):
                k = key_of_item(it, header)
                st = done.get(k)
                if st is not None and not (args.retry_failed and st in BAD_STATUSES):
                    with lock:
                        stats["skipped"] += 1
                    return False
                return True

            batch = []
            for it in iter_csv_items(args.input, args.start, args.limit, keep):
                batch.append(it)
                if len(batch) >= BATCH:
                    process_batch(batch, header)
                    batch = []
            if batch:
                process_batch(batch, header)
        else:
            items, header, idx, headerless = read_xlsx_items(
                args.input, args.start, args.limit)
            print(f"[i] {len(items)} rows | headerless={headerless}")
            for i in range(0, len(items), BATCH):
                process_batch(items[i:i + BATCH], header)
    finally:
        pool.close()
        try:
            csv_file.close()
        except Exception:
            pass

    elapsed = time.time() - t0
    print(f"\n[done] {stats['ok']} OK | {stats['written']} rows written | "
          f"{stats['skipped']} skipped (already done) | {elapsed:.0f}s")
    if args.xlsx:
        print("[i] building xlsx ...", flush=True)
        n = write_xlsx_from_csv(csv_path, os.path.splitext(args.out)[0] + ".xlsx")
        print(f"[out] {csv_path}  ({n} rows, updated live)")
        print(f"[out] {os.path.splitext(args.out)[0] + '.xlsx'}")
    else:
        print(f"[out] {csv_path}  ({stats['written']} rows, updated live)")


_HDR_CACHE = {}


def header_for_batch(path):
    if path in _HDR_CACHE:
        return _HDR_CACHE[path]
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
        first = next(csv.reader(f), None)
    raw = [cell(c) for c in (first or [])]
    header, idx, headerless = map_columns(raw)
    _HDR_CACHE[path] = header
    return header


if __name__ == "__main__":
    main()
