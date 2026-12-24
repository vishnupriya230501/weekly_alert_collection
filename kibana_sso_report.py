"""Download alertmanager L2 alerts from Kibana via SSO (browser login) and build the categorized Excel report.

Usage:
    python kibana_sso_report.py                                   # previous Mon-Sun (Eastern)
    python kibana_sso_report.py --start 2026-12-14 --end 2026-12-20
    python kibana_sso_report.py --start "2026-12-14 08:00" --end "2026-12-14 17:30"

--start / --end are Eastern time. A date-only --end means "through 23:59:59.999 that day".
"""
import argparse
import json
import os
from datetime import datetime, timedelta

from playwright.sync_api import sync_playwright

from weekly_report import COLS, TZ, build_workbook, query, report_window

KIBANA = "https://dsg-observability-p-ddbfc7.kb.eastus.azure.elastic.cloud"
SPACE = "/s/dsg-org"
INDEX = "alertmanager*"
PROFILE_DIR = os.path.join(os.path.expanduser("~"), ".kibana_sso_profile")
MAX_WINDOW = 10000  # Elasticsearch from+size limit per request

SEARCH_JS = """
async ([url, body]) => {
  const r = await fetch(url, {method: 'POST', credentials: 'include',
    headers: {'kbn-xsrf': 'true', 'content-type': 'application/json', 'x-elastic-internal-origin': 'Kibana'},
    body: JSON.stringify(body)});
  return {status: r.status, text: await r.text()};
}
"""


def parse_time(value, is_end):
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(value, fmt).replace(tzinfo=TZ)
        except ValueError:
            continue
        if fmt == "%Y-%m-%d" and is_end:
            return dt + timedelta(days=1)  # exclusive end: next midnight
        return dt + timedelta(minutes=1) if is_end else dt
    raise argparse.ArgumentTypeError(f"Bad date '{value}'. Use YYYY-MM-DD or 'YYYY-MM-DD HH:MM'.")


def search(page, body):
    res = page.evaluate(SEARCH_JS, [f"{KIBANA}{SPACE}/internal/search/es",
                                    {"params": {"index": INDEX, "body": body}}])
    if res["status"] != 200:
        raise RuntimeError(f"Kibana search failed ({res['status']}): {res['text'][:500]}")
    return json.loads(res["text"])["rawResponse"]


def fetch_range(page, start, end):
    """Fetch one window with from/size; split in half if it holds more than MAX_WINDOW hits."""
    q = query(start, end)
    total = search(page, {"size": 0, "track_total_hits": True, "query": q})["hits"]["total"]
    total = total["value"] if isinstance(total, dict) else total
    if total > MAX_WINDOW:
        mid = start + (end - start) / 2
        return fetch_range(page, start, mid) + fetch_range(page, mid, end)
    hits, offset = [], 0
    while offset < total:
        size = min(1000, total - offset)
        r = search(page, {"from": offset, "size": size, "query": q, "_source": False, "fields": COLS,
                          "track_total_hits": True,
                          "sort": [{"@timestamp": "asc"}, {"_doc": "asc"}]})
        batch = r["hits"]["hits"]
        if not batch:
            break
        hits.extend(batch)
        offset += len(batch)
    if len(hits) != total:
        raise RuntimeError(f"Validation failed for {start}..{end}: expected {total}, got {len(hits)}")
    return hits


def wait_for_login(page):
    print("Opening Kibana. Complete SSO login in the browser window if prompted...")
    page.goto(f"{KIBANA}{SPACE}/app/discover", wait_until="domcontentloaded")
    page.wait_for_url(lambda u: u.startswith(KIBANA) and "/app/" in u, timeout=5 * 60 * 1000)
    page.wait_for_load_state("networkidle")
    print("Logged in.")


def writable_path(path):
    """Return path, or path_(n).xlsx if the file is locked (e.g. open in Excel)."""
    base, ext = os.path.splitext(path)
    candidate, n = path, 1
    while True:
        try:
            with open(candidate, "ab"):
                pass
            return candidate
        except PermissionError:
            if candidate == path:
                print(f"'{os.path.basename(path)}' is open/locked (close it in Excel to overwrite).")
            candidate = f"{base}_({n}){ext}"
            n += 1


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--start", help="Start (Eastern): YYYY-MM-DD or 'YYYY-MM-DD HH:MM'")
    ap.add_argument("--end", help="End inclusive (Eastern): YYYY-MM-DD or 'YYYY-MM-DD HH:MM'")
    ap.add_argument("--out", default=os.path.join(os.path.expanduser("~"), "Downloads"), help="Output folder")
    args = ap.parse_args()

    if args.start and args.end:
        start, end = parse_time(args.start, False), parse_time(args.end, True)
    elif args.start or args.end:
        ap.error("Provide both --start and --end, or neither (previous Mon-Sun).")
    else:
        start, end = report_window()
    if end <= start:
        ap.error("--end must be after --start")
    print(f"Range (Eastern): {start:%Y-%m-%d %H:%M} -> {end - timedelta(milliseconds=1):%Y-%m-%d %H:%M:%S}")

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(PROFILE_DIR, channel="msedge", headless=False)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            wait_for_login(page)
            hits = fetch_range(page, start, end)
        finally:
            ctx.close()

    keys = {(h["_index"], h["_id"]) for h in hits}
    if len(keys) != len(hits):
        raise RuntimeError(f"Duplicate records detected: {len(hits)} rows, {len(keys)} unique")

    os.makedirs(args.out, exist_ok=True)
    last_day = end - timedelta(milliseconds=1)
    path = writable_path(os.path.join(
        args.out, f"alertmanager_l2_alerts_by_team_{start:%Y-%m-%d}_to_{last_day:%Y-%m-%d}.xlsx"))
    counts = build_workbook([h.get("fields", {}) for h in hits], path)
    print(f"{len(hits)} alerts -> {counts}")
    print(f"Saved: {path}")


if __name__ == "__main__":
    main()
