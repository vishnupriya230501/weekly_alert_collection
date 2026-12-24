"""Weekly alertmanager L2 report: previous Monday 00:00 -> Sunday 23:59:59.999 (America/New_York)."""
import os
import sys
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import pandas as pd
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

TZ = ZoneInfo("America/New_York")
ES_URL = (os.environ.get("ES_URL") or "https://dsg-observability-p-ddbfc7.es.eastus.azure.elastic.cloud").rstrip("/")
INDEX = "alertmanager*"
OUT_DIR = os.environ.get("OUT_DIR", "output")

COLS = ["@timestamp", "alert.annotations.summary", "alert.annotations.destinations",
        "alert.labels.Description", "alert.labels.alertname",
        "alert.annotations.escalation_support_group", "alert.labels.supportGroup",
        "monitoring_source", "alert.status"]
WIDTHS = [22, 50, 22, 40, 36, 30, 36, 18, 12]

MAPPING = {
    "Stores": ["Tech-L2-StoreServicesAndExperiences"],
    "Omni": ["Tech-L2-Omni", "Tech-EOMSupport", "Tech-FulfillmentTechnology", "Tech-L2-CustomerInteraction"],
    "Ecomm": ["Tech-L2-CustomerMobileTechnology", "Tech-L2-BOTF-API", "Tech-L2-TOTF-API",
              "Tech-L2-TOTF-UI", "Tech-L2-listandservices", "Tech-L2-ListAndOrder-API",
              "Tech-L2-eCommAndMobile"],
    "DNA": ["Tech-L2-EBIRDataWarehousing", "Tech-L2-DEDS"],
    "DPS": ["Tech-L2-DataPlatforms", "Tech-Athlete-MLE"],
    "Marketing": ["Tech-AthleteRecord", "Tech-L2-AthleteRecord", "Tech-L2-Loyalty", "Tech-L2-SecuredAthlete",
                  "Tech-L2-ExternalCommunications", "Tech-L2-ContentManagementSystems"],
}
LOOKUP = {g.lower(): s for s, gs in MAPPING.items() for g in gs}


def report_window(now=None):
    now = (now or datetime.now(TZ)).astimezone(TZ)
    this_monday = (now - timedelta(days=now.weekday())).replace(hour=0, minute=0, second=0, microsecond=0)
    return this_monday - timedelta(days=7), this_monday  # [start, end)


def query(start, end):
    utc = ZoneInfo("UTC")
    return {"bool": {
        "filter": [
            {"range": {"@timestamp": {"gte": start.astimezone(utc).isoformat(),
                                      "lt": end.astimezone(utc).isoformat()}}},
            {"match_phrase": {"alert.status": "firing"}},
            {"match_phrase": {"alert.annotations.destinations": "l2_Alerts"}}],
        "must_not": [
            {"match_phrase": {"alert.labels.supportGroup.keyword": "Tech-PaymentsTeam"}},
            {"match_phrase": {"alert.labels.supportGroup.keyword": "Tech-Payments"}}]}}


def fetch(start, end):
    s = requests.Session()
    s.headers.update({"Authorization": f"ApiKey {os.environ['ELASTIC_API_KEY']}",
                      "Content-Type": "application/json"})
    q = query(start, end)
    r = s.post(f"{ES_URL}/{INDEX}/_count", json={"query": q}, timeout=60)
    r.raise_for_status()
    expected = r.json()["count"]

    r = s.post(f"{ES_URL}/{INDEX}/_pit", params={"keep_alive": "2m"}, timeout=60)
    r.raise_for_status()
    pit_id = r.json()["id"]
    rows, ids, after = [], set(), None
    try:
        while True:
            body = {"size": 1000, "query": q, "_source": False, "fields": COLS,
                    "pit": {"id": pit_id, "keep_alive": "2m"},
                    "sort": [{"@timestamp": "asc"}, {"_shard_doc": "asc"}]}
            if after:
                body["search_after"] = after
            r = s.post(f"{ES_URL}/_search", json=body, timeout=120)
            r.raise_for_status()
            j = r.json()
            pit_id = j.get("pit_id", pit_id)
            hits = j["hits"]["hits"]
            if not hits:
                break
            for h in hits:
                ids.add((h["_index"], h["_id"]))
                rows.append(h["fields"])
            after = hits[-1]["sort"]
    finally:
        s.delete(f"{ES_URL}/_pit", json={"id": pit_id}, timeout=60)

    if len(rows) != expected or len(ids) != len(rows):
        raise RuntimeError(f"Validation failed: count={expected}, fetched={len(rows)}, unique={len(ids)}")
    return rows


def build_workbook(rows, path):
    df = pd.DataFrame([{c: ", ".join(map(str, r.get(c, []))) for c in COLS} for r in rows], columns=COLS)
    if len(df):
        df["@timestamp"] = (pd.to_datetime(df["@timestamp"], utc=True, format="ISO8601")
                            .dt.tz_convert("America/New_York").dt.tz_localize(None))
        df = df.sort_values("@timestamp", ascending=False, kind="stable").reset_index(drop=True)
    sheet = df["alert.labels.supportGroup"].str.strip().str.lower().map(LOOKUP).fillna("Others")
    green = PatternFill("solid", fgColor="00B050")

    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="alerts")
        ws = w.sheets["alerts"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, wd in enumerate(WIDTHS, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = wd

        counts = {}
        for name in list(MAPPING) + ["Others"]:
            part = df[sheet == name]
            counts[name] = len(part)
            part.to_excel(w, index=False, sheet_name=name)
            ws = w.sheets[name]
            for i, wd in enumerate(WIDTHS, 1):
                c = ws.cell(1, i)
                ws.column_dimensions[c.column_letter].width = wd
                c.fill, c.font = green, Font(bold=True, color="FFFFFF")
                c.alignment = Alignment(vertical="center")
            ws.freeze_panes = "A2"
            if len(part):
                t = Table(displayName=f"t_{name}", ref=ws.dimensions)
                t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium7", showRowStripes=True)
                ws.add_table(t)

    if sum(counts.values()) != len(df):
        raise RuntimeError(f"Categorization mismatch: {counts} vs {len(df)}")
    return counts


def main():
    force = "--force" in sys.argv
    now = datetime.now(TZ)
    # Scheduled twice (EST/EDT UTC offsets); only the run landing at Monday 00:xx New York time proceeds.
    if not force and not (now.weekday() == 0 and now.hour == 0):
        print(f"Skipping: {now.isoformat()} is not Monday 12 AM Eastern")
        return
    start, end = report_window(now)
    rows = fetch(start, end)
    os.makedirs(OUT_DIR, exist_ok=True)
    name = f"alertmanager_l2_alerts_by_team_{start:%Y-%m-%d}_to_{(end - timedelta(days=1)):%Y-%m-%d}.xlsx"
    path = os.path.join(OUT_DIR, name)
    counts = build_workbook(rows, path)
    print(f"{start} -> {end}: {len(rows)} alerts {counts}\nSaved {path}")


if __name__ == "__main__":
    main()
