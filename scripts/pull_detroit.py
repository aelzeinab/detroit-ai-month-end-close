"""Pull and profile City of Detroit Open Checkbook payments (public, unaudited, historical).

  python pull_detroit.py schema
  python pull_detroit.py months                       rows by accounting month and department
  python pull_detroit.py pull 2020-06 "DEPT" ["DEPT"]  save raw rows for one month

Only party_type = ORGANIZATION is ever requested, so private individuals never reach disk.
Raw responses are saved unchanged; cleaning happens in a later step.
"""
import csv
import json
import re
import sys
import time
import urllib.parse
import urllib.request
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timezone
from pathlib import Path

LAYER = ("https://services2.arcgis.com/qvkbeam7Wirps6zC/arcgis/rest/services/"
         "Vendor_Spending/FeatureServer/0")
ROOT = Path(__file__).resolve().parent.parent
ORG = "party_type = 'ORGANIZATION'"
CHUNK = 2000  # the service returns at most 2,000 rows per request


def get(url, **params):
    params["f"] = "json"
    full = url + "?" + urllib.parse.urlencode(params)
    for attempt in range(4):
        try:
            with urllib.request.urlopen(full, timeout=90) as r:
                body = json.load(r)
            break
        except OSError:
            if attempt == 3:
                raise
            time.sleep(2 ** attempt)
    if "error" in body:
        raise SystemExit(f"Service error: {body['error']}")
    return body


def parse_date(text):
    """Return a date, or None. The City's text dates are DAY/MONTH/YEAR.

    Evidence: every accounting_date with a part above 12 has it first, and the month
    agrees with period_name on over 96% of rows when read this way.
    """
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})", str(text or "").strip())
    if not m:
        return None
    day, month, year = map(int, m.groups())
    try:
        return date(year + 2000 if year < 100 else year, month, day)
    except ValueError:
        return None


def scan(fields="*", keep=lambda row: True, first=None, last=None):
    """Read organization rows in object-id blocks and return those that pass keep.

    Filtering or grouping on this table's text columns times out on the server,
    so the filtering happens here.
    """
    if first is None or last is None:
        stats = [{"statisticType": k, "onStatisticField": "ObjectId",
                  "outStatisticFieldName": k} for k in ("min", "max")]
        ends = get(LAYER + "/query", where="1=1",
                   outStatistics=json.dumps(stats))["features"][0]["attributes"]
        first, last = first or ends["min"], last or ends["max"]

    def block(low):
        body = get(LAYER + "/query", outFields=fields, returnGeometry="false",
                   where=f"ObjectId >= {low} AND ObjectId < {min(low + CHUNK, last + 1)} AND {ORG}")
        if body.get("exceededTransferLimit"):
            raise SystemExit(f"Block at {low} was cut short")
        return [f["attributes"] for f in body["features"] if keep(f["attributes"])]

    with ThreadPoolExecutor(4) as pool:
        return [row for part in pool.map(block, range(first, last + 1, CHUNK)) for row in part]


def schema():
    meta = get(LAYER)
    print("max rows per request:", meta.get("maxRecordCount"))
    for f in meta["fields"]:
        print(f"  {f['name']:32}{f['type']}")
    print("all rows:", get(LAYER + "/query", where="1=1", returnCountOnly="true")["count"])
    print("organization rows:", get(LAYER + "/query", where=ORG, returnCountOnly="true")["count"])


def months():
    counts, bad = Counter(), Counter()
    for r in scan("accounting_date,agency_desc"):
        d = parse_date(r["accounting_date"])
        if d is None:
            bad[r["accounting_date"]] += 1
        else:
            counts[(f"{d:%Y-%m}", r["agency_desc"])] += 1
    path = ROOT / "data" / "rows_by_month_department.csv"
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["month", "department", "rows"])
        w.writerows([m, a, n] for (m, a), n in sorted(counts.items(), key=str))
    print("saved", path, "| unparsed dates:", dict(bad.most_common(10)))
    for (m, a), n in sorted(counts.items(), key=str):
        if 150 <= n <= 300:
            print(m, n, a)


def pull(month, departments):
    def keep(r):
        d = parse_date(r["accounting_date"])
        return d and f"{d:%Y-%m}" == month and r["agency_desc"] in departments

    data = scan(keep=keep)
    if not data:
        raise SystemExit("No rows matched; check the department spelling in the months report")
    folder = ROOT / "inbox" / month
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "REAL_detroit_open_checkbook.csv"
    if path.exists():
        raise SystemExit(f"{path} exists; raw files are never overwritten")
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(data[0]))
        w.writeheader()
        w.writerows(data)
    (ROOT / "data" / f"source_{month}.json").write_text(json.dumps({
        "source": LAYER, "filter": {"party_type": "ORGANIZATION", "accounting month": month,
                                     "agency_desc": departments}, "rows": len(data),
        "pulled_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "note": "Real City of Detroit data, unaudited, historical. Organizations only."}, indent=2))
    print("saved", len(data), "rows to", path)


if __name__ == "__main__":
    args = sys.argv[1:]
    if args == ["schema"]:
        schema()
    elif args == ["months"]:
        months()
    elif len(args) >= 3 and args[0] == "pull":
        pull(args[1], args[2:])
    else:
        raise SystemExit(__doc__)
