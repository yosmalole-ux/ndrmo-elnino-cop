#!/usr/bin/env python3
"""WAF land water carting -> Delivery rows (one row per WAF station per day).

Source: "For NDRMO - WAF_Water_Cart_Master_Sheet_<date>.xlsx" in Drive folder 04 Clean Water > WAF,
sheet "Daily Log" (one row per truck per day: Date, Plate, Region, Station, Class, Focus area, Trips,
Volume carted (L), Service requests ...). Agreed with Yos on 3 Dec 2026: add WAF carting to the
Delivery tab as one row per station per day; Request ID left blank (a station-day serves many
places); Division filled from the WAF region so the Tracker counts it by division.

Each station-day keeps a stable key (wkey = "WAF|<station>|<YYYY-MM-DD>") so re-runs update the same
row when WAF corrects a figure instead of adding it again. Only rows that came from this script are
touched; rows typed by the team are never changed.

Usage: python3 tools/waf_carting.py <master.xlsx> [--title "<Drive file title>"] [--seed-out <xlsx>]
  --seed-out writes the NEW rows only, in Delivery column order without a header, so a large first
  load can be pasted into the sheet without retyping (see the scheduled-task instructions).
"""
import argparse, collections, datetime, json, os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from im_sync import read_D, write_D, TABLES, dcols, cellval  # noqa: E402

RID = {"Western": "W-03", "Northern": "W-02", "Central": "W-01"}  # WAF carting trucks by region


def fmt_date(d):
    return f"{d.day} {d.strftime('%b')} {d.year}"


def load_log(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["Daily Log"]
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, r in enumerate(rows[:15]) if r and r[0] == "Date")
    hdr = [str(h or "").strip() for h in rows[hdr_i]]
    ix = {k: next(i for i, h in enumerate(hdr) if h.lower().startswith(k.lower())) for k in
          ("Date", "Plate", "Region", "Station", "Class", "Focus area", "Trips", "Volume carted")}
    out = []
    for r in rows[hdr_i + 1:]:
        if not r or not r[ix["Date"]] or r[ix["Volume carted"]] in (None, ""):
            continue
        d = r[ix["Date"]]
        d = d.date() if hasattr(d, "date") else datetime.date.fromisoformat(str(d)[:10])
        try:
            vol = float(r[ix["Volume carted"]])
        except (TypeError, ValueError):
            continue
        out.append({"date": d, "plate": r[ix["Plate"]], "region": r[ix["Region"]], "station": r[ix["Station"]],
                    "cls": r[ix["Class"]], "focus": r[ix["Focus area"]], "trips": float(r[ix["Trips"]] or 0), "L": vol})
    return out


def station_days(log):
    g = collections.OrderedDict()
    for x in sorted(log, key=lambda x: (x["date"], x["region"] or "", x["station"] or "")):
        k = (x["date"], x["region"], x["station"])
        a = g.setdefault(k, {"L": 0, "trips": 0, "plates": set(), "focus": collections.Counter(), "cls": collections.Counter()})
        a["L"] += x["L"]; a["trips"] += x["trips"]; a["plates"].add(x["plate"])
        if x["focus"]:
            a["focus"][str(x["focus"]).strip()] += 1
        if x["cls"]:
            a["cls"][x["cls"]] += 1
    return g


def num(v):
    return int(v) if float(v).is_integer() else v


def merge(D, g, title):
    # WAF land carting goes to the Water Carting Requests sheet (D.cdel) since 10 Dec 2026; DEL- numbers stay unique
    asg = D.setdefault("cdel", [])
    by_key = {x.get("wkey"): x for x in asg + D["res"]["asg"] if x.get("wkey")}
    nums = [int(x["id"][4:]) for x in asg + D["res"]["asg"] if str(x.get("id", "")).startswith("DEL-") and x["id"][4:].isdigit()]
    nxt = max(nums or [0]) + 1
    new, changed = [], []
    for (d, region, station), a in g.items():
        key = f"WAF|{station}|{d.isoformat()}"
        focus = ", ".join(f"{f} ({n})" if n > 1 else f for f, n in a["focus"].most_common(6))
        more = len(a["focus"]) - 6
        rec = {"to": f"{station} station area (WAF)", "item": "Water carting (L)", "qn": num(a["L"]), "qu": "L",
               "means": f"WAF trucks – {len(a['plates'])} trucks, {num(a['trips'])} trips",
               "ddel": fmt_date(d), "status": "Delivered", "rid": RID.get(region, ""), "div": region if region in RID else "",
               "purpose": ("Focus areas: " + focus + (f" and {more} more" if more > 0 else "")) if focus else "",
               "src": f"WAF Water Cart Master Sheet – Daily Log ({title})", "qref": None}
        if key in by_key:
            x = by_key[key]
            diff = {k: (x.get(k), v) for k, v in rec.items() if k in ("qn", "means", "purpose") and x.get(k) != v}
            if diff:
                x.update({k: v[1] for k, v in diff.items()})
                x["src"] = rec["src"]
                changed.append({"id": x["id"], "key": key, "changes": {k: [str(a), str(b)] for k, (a, b) in diff.items()}})
        else:
            rec.update({"id": f"DEL-{nxt:04d}", "wkey": key, "note": "", "appr": None, "dappr": None, "ddisp": None,
                        "recv": "", "cost": None})
            nxt += 1
            asg.append(rec)
            new.append(rec)
    return new, changed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--title", default="")
    ap.add_argument("--seed-out")
    a = ap.parse_args()
    D = read_D()
    g = station_days(load_log(a.xlsx))
    new, changed = merge(D, g, a.title or os.path.basename(a.xlsx))
    from tracker_migrate import derive
    derive(D)
    write_D(D)
    if a.seed_out and new:
        from openpyxl import Workbook
        sp = next(s for s in TABLES["carting"]["sheets"] if s["name"] == "Deliveries")
        wb = Workbook(); ws = wb.active; ws.title = "seed"
        for r in new:
            ws.append([cellval(r.get(f)) for f, _ in dcols(sp)])
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    c.number_format = "@"
        wb.save(a.seed_out)
    tot = collections.Counter()
    for (d, region, station), v in g.items():
        tot[region] += v["L"]
    print(json.dumps({"station_days": len(g), "new": len(new), "updated": len(changed), "changes": changed[:20],
                      "first_new": new[0]["id"] if new else None, "last_new": new[-1]["id"] if new else None,
                      "litres_by_region": {k: num(v) for k, v in tot.items()},
                      "last_day": max(d for d, _, _ in g).isoformat() if g else None}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    sys.exit(main())
