#!/usr/bin/env python3
"""Export the COP dashboard's data tables (const D in index.html) to dated .xlsx
files for the Information Management folders, so the IM tables match the dashboard.

Only tables whose dashboard data changed since --base (a git commit) are exported,
unless --all is given. Writes the files and a manifest.json (title, Drive folder id,
local path) to --out. Never touches Drive itself; the caller uploads each file as a
new file (disableConversionToGoogleType true) and never overwrites existing ones.

Usage:
  python3 tools/export_tables.py --stamp "3 Dec 2026 AM" --base <commit> --out <dir>
  python3 tools/export_tables.py --stamp "3 Dec 2026 AM" --all --out <dir>
"""
import argparse, json, os, subprocess, sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FOLDERS = {
    "matrix": "12sz8Mx1rlejVB5Kv7Uzg3_2bAlyCeHLX",      # 01 Cluster and Div Matrix
    "comm": "1nYxJgcUhMBYUToT9w53gihWy56iZxl38",        # 02 Community Water Status
    "req": "1NWUS98gd-Qa8YxfGiIR4zzn_yJ-XAm3u",         # 03 Request and Offers Tracker
    "waf": "1Vru-n9IbJs2npBBoka8IKIk6Cod40EIE",         # 04 Clean Water > WAF
    "mrd": "19FcktC2yhik1fePMa9AZv0lvlf8Bw1Z9",         # 04 Clean Water > MRD
    "media": "1fBM-KBPNPuATIRiKPhT3Py6asjA6hu8y",       # 05 Media Monitoring
    "assess": "1zFXIx7WcMrlXlQncE1S5aV49ArWRk0D9",      # 06 Assessment
}
# table -> dashboard keys that feed it
KEYS = {
    "matrix": ["mat"], "comm": ["comm"], "req": ["req", "res"], "waf": ["cart"],
    "mrd": ["mrd", "bhdeploy", "retic"], "media": ["media", "fire"], "assess": ["assess"],
}
TITLES = {
    "matrix": "El Nino Cluster Matrix",
    "comm": "Community Water Status - Combined (COP)",
    "req": "Requests, Resources and Offers - COP extract",
    "waf": "Water Carting - Land and Maritime (COP)",
    "mrd": "MRD Boreholes - Reticulation Status and Deployment 1",
    "media": "El Nino Media Monitoring",
    "assess": "Joint Assessment Progress",
}
CLUSTERS = [("WAF", "Infrastructure (WAF and EFL)"), ("WASH", "WASH"), ("EDU", "Education"),
            ("FSL", "Food Security & Livelihoods"), ("SP", "Safety & Protection"),
            ("MEDIA", "Media"), ("COMM", "DivEOCs & community water")]
VIEWS = [("situation", "Situation"), ("activities", "Activities"),
         ("priorities", "Priorities"), ("next", "Next 7 days")]
DIVS = ["Western", "Northern", "Central", "Eastern", "National"]


def load_D(text):
    i = text.index("const D = ") + 10
    return json.JSONDecoder().raw_decode(text, i)[0]


def cell(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, list):
        return "; ".join(str(cell(x)) for x in v if x not in (None, ""))
    if isinstance(v, dict):
        return "; ".join(f"{k}: {cell(x)}" for k, x in v.items() if x not in (None, ""))
    return str(v)


HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")


def sheet(wb, name, title, cols, rows, widths=None):
    ws = wb.create_sheet(name[:31])
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([])
    ws.append([c[1] for c in cols])
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in rows:
        ws.append([cell(r.get(k) if isinstance(r, dict) else r[i]) for i, (k, _) in enumerate(cols)])
    for i, (k, _) in enumerate(cols, 1):
        w = (widths or {}).get(k, 16)
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A4"
    return ws


def build_matrix(D, wb, stamp):
    m = D["mat"]
    for key, label in VIEWS:
        rows = []
        for ck, cl in CLUSTERS:
            r = {"cl": cl}
            for d in DIVS:
                r[d] = (m.get(key, {}).get(d, {}) or {}).get(ck, "")
            rows.append(r)
        sheet(wb, label, f"El Niño cluster and division matrix – {label} – COP {stamp}",
              [("cl", "Cluster")] + [(d, d) for d in DIVS], rows,
              {"cl": 22, **{d: 60 for d in DIVS}})


def build_comm(D, wb, stamp):
    cols = [("division", "Division"), ("province", "Province"), ("tikina", "Tikina"),
            ("district", "District"), ("community", "Community"), ("hh", "Households"),
            ("pop", "Population"), ("pop_est", "Population estimated (FBOS)"),
            ("source", "Water source"), ("storage", "Storage"), ("access", "Access"),
            ("status_raw", "Status as reported"), ("status", "Status (COP)"),
            ("remarks", "Remarks"), ("note", "Note"), ("date", "Date"),
            ("lat", "Latitude"), ("lon", "Longitude"), ("loc_match", "Location match")]
    sheet(wb, "Community water", f"Community water status – COP {stamp}", cols, D["comm"],
          {"community": 26, "remarks": 40, "note": 40, "status_raw": 22})


def build_req(D, wb, stamp):
    cols = [("ref", "Ref"), ("div", "Division"), ("prov", "Province"), ("area", "Area"),
            ("name", "Place / requester"), ("ftype", "Facility type"), ("req", "Request"),
            ("qty", "Quantity"), ("L", "Litres"), ("pop", "Population"), ("hh", "Households"),
            ("date", "Date"), ("status", "Status"), ("esc", "Escalated"), ("escd", "Escalated on"),
            ("dec", "Decision"), ("own", "Owner"), ("notes", "Notes"), ("src", "Source"),
            ("oref", "Original ref"), ("lat", "Latitude"), ("lon", "Longitude")]
    sheet(wb, "Requests", f"Requests – COP {stamp}", cols, D["req"],
          {"name": 34, "notes": 40, "src": 30, "own": 24})
    R = D["res"]
    sheet(wb, "Resources and offers", f"Resources and offers – COP {stamp}",
          [("id", "ID"), ("cat", "Category"), ("res", "Resource"), ("holder", "Holder"),
           ("qty", "Quantity"), ("unit", "Unit"), ("cap", "Capacity"), ("listed", "As listed"),
           ("loc", "Location"), ("div", "Division"), ("cost", "Cost"), ("type", "Type"),
           ("status", "Status"), ("note", "Note"), ("src", "Source")], R.get("avail", []),
          {"res": 34, "holder": 26, "note": 40, "src": 30})
    sheet(wb, "Matches", f"Matches (resource to request) – COP {stamp}",
          [("id", "ID"), ("date", "Date"), ("qref", "Request ref"), ("to", "To"), ("div", "Division"),
           ("res", "Resource"), ("holder", "Holder"), ("qty", "Quantity"), ("unit", "Unit"),
           ("purpose", "Purpose"), ("by", "Requested by"), ("appr", "Approved by"),
           ("dappr", "Approved on"), ("ddisp", "Dispatched"), ("status", "Status"),
           ("ddel", "Delivered"), ("cost", "Cost"), ("src", "Source"), ("note", "Note")],
          R.get("asg", []))
    sheet(wb, "Needs", f"Needs and funding – COP {stamp}",
          [("id", "ID"), ("area", "Area"), ("item", "Item"), ("qty", "Quantity"), ("cost", "Cost"),
           ("target", "Target"), ("fund", "Funding"), ("funded", "Funded"), ("gap", "Gap"),
           ("note", "Note"), ("src", "Source")], R.get("needs", []), {"item": 34, "note": 40})


def build_waf(D, wb, stamp):
    C = D["cart"]
    mar = C.get("mar", {})
    sheet(wb, "Maritime (ArcGIS)", f"Maritime water carting – {mar.get('src', '')} – COP {stamp}",
          [("fid", "FID"), ("loc", "Locality"), ("div", "Division"), ("v", "Vessel"),
           ("amt", "Amount (as entered)"), ("L", "Litres delivered"), ("jetty", "Jetty"),
           ("fac", "Facility"), ("status", "Status"), ("trips", "Trips"),
           ("lat", "Latitude"), ("lon", "Longitude")], mar.get("rows", []), {"loc": 30})
    sheet(wb, "Land carting by place", f"WAF land carting by place (approximate) – COP {stamp}",
          [("name", "Place"), ("log", "Name in WAF log"), ("lvl", "Location level"), ("kind", "Kind"),
           ("div", "Division"), ("st", "WAF station"), ("L", "Litres (total)"),
           ("L7", "Litres (last 7 days)"), ("trips", "Trips"), ("days", "Days served"),
           ("last", "Last delivery"), ("cls", "Class"), ("lat", "Latitude"), ("lon", "Longitude")],
          C.get("pts", []), {"name": 28, "log": 28})
    s = C.get("sum", {})
    sheet(wb, "Unplaced by station", f"Land carting not placed on the map, by station – COP {stamp}",
          [(0, "Station"), (1, "Deliveries"), (2, "Litres")], s.get("unplaced", []))


def build_mrd(D, wb, stamp):
    rows = []
    for m in D["mrd"]:
        r = dict(m)
        nr = m.get("near") or {}
        r["near_name"], r["near_status"], r["near_km"] = nr.get("name"), nr.get("status"), nr.get("km")
        rows.append(r)
    sheet(wb, "Borehole reticulation", f"MRD boreholes – reticulation status – COP {stamp}",
          [("no", "No."), ("name", "Borehole / place"), ("bhno", "Borehole No."), ("yr", "Year"),
           ("prov", "Province"), ("div", "Division"), ("isl", "Island"), ("st", "Drilling result"),
           ("ret", "Reticulated"), ("cat", "Category"), ("retby", "Reticulation by"),
           ("pop", "Population"), ("hh", "Households"), ("wst", "Community water status"),
           ("near_name", "Nearest community"), ("near_status", "Its water status"),
           ("near_km", "Distance (km)"), ("rem", "Remarks"), ("posnote", "Position source"),
           ("lat", "Latitude"), ("lon", "Longitude")], rows, {"name": 24, "cat": 34, "rem": 50})
    B = D.get("bhdeploy") or {}
    srows = []
    for s in B.get("sites", []):
        r = dict(s)
        for k, v in (s.get("reg") or {}).items():
            r["reg_" + k] = v
        srows.append(r)
    sheet(wb, "Deployment 1 sites", f"MRD Deployment 1 sites – to {B.get('asof', '')} – {B.get('src', '')}",
          [("no", "No."), ("site", "Site"), ("area", "Area (deployment list)"), ("priority", "Priority"),
           ("team", "Team"), ("date", "Date"), ("status", "Status"), ("reg_loc", "Register location"),
           ("reg_bh", "Borehole No."), ("reg_prov", "Province (register)"), ("reg_div", "Division"),
           ("reg_retic", "Reticulation"), ("reg_pump", "Pump test"), ("reg_depth", "Depth (m)"),
           ("reg_q", "Discharge (L/s)"), ("reg_yr", "Drilled"), ("note", "Note"), ("flag", "To confirm"),
           ("lat", "Latitude"), ("lon", "Longitude")], srows, {"site": 26, "status": 22, "note": 44, "flag": 40})
    sheet(wb, "Deployment 1 teams", f"MRD Deployment 1 teams – to {B.get('asof', '')}",
          [("team", "Team"), ("site", "Site"), ("date", "Date"), ("people", "People"), ("mrd", "MRD"),
           ("rfmf", "RFMF"), ("waf", "WAF"), ("vehicles", "4WD"), ("equipment", "Equipment")],
          B.get("teams", []), {"site": 26, "equipment": 34})


def build_media(D, wb, stamp):
    cols = [("date", "Date"), ("div", "Division"), ("loc", "Location"), ("outlet", "Outlet"),
            ("sentLabel", "Sentiment"), ("headline", "Headline"), ("text", "Summary"), ("url", "Link")]
    sheet(wb, "Media", f"Media monitoring (unverified) – COP {stamp}", cols, D["media"],
          {"headline": 34, "text": 60, "url": 30})
    if D.get("fire"):
        sheet(wb, "Fires", f"Fire reports in the media (unverified) – COP {stamp}",
              [("date", "Date"), ("loc", "Location"), ("outlet", "Outlet"), ("type", "Type"),
               ("text", "Summary")], D["fire"], {"text": 60})


def build_assess(D, wb, stamp):
    A = D["assess"]
    sheet(wb, "Progress", f"Joint multisectoral assessment – progress to {A.get('asof', '')} – {A.get('src', '')}",
          [(0, "Division"), (1, "Target area"), (2, "Target communities"), (3, "Assessed"),
           (4, "Water sources"), (5, "Households")], A["prog"], {1: 22})
    sheet(wb, "Assessed places", f"Assessed places – to {A.get('asof', '')} (KoBo field data, not validated)",
          [("name", "Place"), ("div", "Division"), ("area", "Area"), ("tik", "Tikina"),
           ("forms", "Forms"), ("days", "Safe water left"), ("alt", "Other safe source"),
           ("pop", "Population"), ("hh", "Households"), ("d1", "First form"), ("d2", "Last form"),
           ("lat", "Latitude"), ("lon", "Longitude")], A["pts"], {"name": 28, "days": 18})


BUILDERS = {"matrix": build_matrix, "comm": build_comm, "req": build_req, "waf": build_waf,
            "mrd": build_mrd, "media": build_media, "assess": build_assess}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--html", default="index.html")
    ap.add_argument("--stamp", required=True, help='e.g. "3 Dec 2026 AM"')
    ap.add_argument("--base", help="git commit to compare with (export changed tables only)")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    D = load_D(open(a.html, encoding="utf-8").read())
    if a.all or not a.base:
        todo = list(BUILDERS)
    else:
        old = subprocess.run(["git", "show", f"{a.base}:{a.html}"], capture_output=True, text=True, check=True).stdout
        D0 = load_D(old)
        todo = [t for t in BUILDERS if any(D.get(k) != D0.get(k) for k in KEYS[t])]
    os.makedirs(a.out, exist_ok=True)
    man = []
    for t in todo:
        wb = Workbook()
        wb.remove(wb.active)
        BUILDERS[t](D, wb, a.stamp)
        title = f"{TITLES[t]} - {a.stamp}.xlsx"
        path = os.path.abspath(os.path.join(a.out, title))
        wb.save(path)
        man.append({"table": t, "title": title, "folder": FOLDERS[t], "path": path})
    json.dump(man, open(os.path.join(a.out, "manifest.json"), "w"), indent=1)
    print(json.dumps(man, indent=1))


if __name__ == "__main__":
    sys.exit(main())
