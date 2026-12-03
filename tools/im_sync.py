#!/usr/bin/env python3
"""Keep the Information Management (IM) Google Sheets in step with the COP dashboard.

One Google Sheet per table (ids in tools/im_state.json). Each run:
  1. pull  – compare each sheet (read with Google Sheets get_values) with what the last
             run wrote to it (the dashboard data at im_state.json "pushed_commit"); every
             difference is a manual edit by the team and is applied to index.html (D).
  2. (the run updates the dashboard from new reports and commits)
  3. push  – work out which cells of each sheet differ from the updated dashboard and print
             the Google Sheets writes needed (update_values ranges and append rows).
  4. mark  – after the writes are done, record the commit that was pushed.

Commands
  python3 tools/im_sync.py export --stamp "3 Dec 2026 PM" --out im_out [--tables t1,t2]
      Build .xlsx files of the tables (used once to create the Google Sheets).
  python3 tools/im_sync.py pull --table matrix --values matrix=<get_values json> [...]
      <get_values json> is the saved result of get_values on range "<Sheet>!A1:ZZ5000" for
      each sheet of the table, given as SheetName=path (one per sheet).
      Applies manual edits to index.html and prints them (JSON).
  python3 tools/im_sync.py push --table matrix --stamp "3 Dec 2026 PM" --values <as for pull>
      Prints the writes needed: [{"range": "...", "values": [[...]]}] plus "append" lists.
  python3 tools/im_sync.py mark --tables all --commit <sha>
"""
import argparse, json, os, re, subprocess, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

HERE = os.path.dirname(os.path.abspath(__file__))
STATE = os.path.join(HERE, "im_state.json")

# ----------------------------------------------------------------------------- helpers

def load_D(text):
    i = text.index("const D = ") + 10
    D, e = json.JSONDecoder().raw_decode(text, i)
    return D, i, e


def read_D(path="index.html"):
    return load_D(open(path, encoding="utf-8").read())[0]


def write_D(D, path="index.html"):
    t = open(path, encoding="utf-8").read()
    _, i, e = load_D(t)
    js = json.dumps(D, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    open(path, "w", encoding="utf-8").write(t[:i] + js + t[e:])


def D_at(commit, path="index.html"):
    out = subprocess.run(["git", "show", f"{commit}:{path}"], capture_output=True, text=True, check=True).stdout
    return load_D(out)[0]


def cellval(v):
    """Value as written to the sheet."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, list):
        return "; ".join(str(cellval(x)) for x in v if x not in (None, ""))
    if isinstance(v, dict):
        return "; ".join(f"{k}: {cellval(x)}" for k, x in v.items() if x not in (None, ""))
    return str(v)


NUM = re.compile(r"^-?[\d,]*\.?\d+(e-?\d+)?$", re.I)


def norm(v):
    """Comparable form of a sheet or dashboard value."""
    v = cellval(v)
    if isinstance(v, (int, float)):
        return ("n", round(float(v), 6))
    s = str(v).strip()
    if NUM.match(s.replace(" ", "")):
        try:
            return ("n", round(float(s.replace(",", "").replace(" ", "")), 6))
        except ValueError:
            pass
    return ("s", s.replace("\r\n", "\n"))


def parse_like(new, old):
    """Turn a sheet string into the type the dashboard field had."""
    s = "" if new is None else str(new).strip()
    if isinstance(old, bool):
        return s.lower() in ("yes", "true", "1")
    if isinstance(old, (int, float)) or (old is None and NUM.match(s.replace(" ", "") or "x")):
        if s == "":
            return None
        try:
            f = float(s.replace(",", "").replace(" ", ""))
            return int(f) if f.is_integer() and not isinstance(old, float) else f
        except ValueError:
            return s
    if old is None and s == "":
        return None
    return s

# ----------------------------------------------------------------------------- table specs
# A sheet spec: name, title(D, stamp), cols [(field, label)], rows(D) -> list of row dicts
# (row dicts are the live D objects, or wrappers with get/set), key field, and whether new
# rows typed into the sheet may be added to the dashboard (append_to(D) -> list or None).

CLUSTERS = [("WAF", "Infrastructure (WAF and EFL)"), ("WASH", "WASH"), ("EDU", "Education"),
            ("FSL", "Food Security & Livelihoods"), ("SP", "Safety & Protection"),
            ("MEDIA", "Media"), ("COMM", "DivEOCs & community water")]
VIEWS = [("situation", "Situation"), ("activities", "Activities"),
         ("priorities", "Priorities"), ("next", "Next 7 days")]
DIVS = ["Western", "Northern", "Central", "Eastern", "National"]


class Proxy(dict):
    """Row view whose fields map to other places in D (flattened / computed rows)."""
    def __init__(self, getters, setters):
        super().__init__({k: g() for k, g in getters.items()})
        self.setters = setters

    def put(self, k, v):
        if k in self.setters:
            self.setters[k](v)
            self[k] = v
            return True
        return False


def put(row, k, v):
    if isinstance(row, Proxy):
        return row.put(k, v)
    if isinstance(row.get(k), (list, dict)):
        return False  # structured field: not editable from the sheet
    row[k] = v
    return True


def matrix_rows(view):
    def f(D):
        out = []
        for ck, cl in CLUSTERS:
            g = {"key": (lambda cl=cl: cl)}
            s = {}
            for d in DIVS:
                g[d] = (lambda d=d, ck=ck: (D["mat"].get(view, {}).get(d, {}) or {}).get(ck, ""))
                s[d] = (lambda v, d=d, ck=ck: D["mat"].setdefault(view, {}).setdefault(d, {}).__setitem__(ck, v or ""))
            out.append(Proxy(g, s))
        return out
    return f


def flat_rows(lst_fn, nested):
    """Rows with nested dict fields flattened as prefix_field (e.g. reg_loc, near_km)."""
    def f(D):
        out = []
        for r in lst_fn(D):
            g, s = {}, {}
            for k in r:
                if k in nested:
                    continue
                g[k] = (lambda r=r, k=k: r.get(k))
                s[k] = (lambda v, r=r, k=k: r.__setitem__(k, v))
            for nk, pre in nested.items():
                sub = r.get(nk) or {}
                for k in (sub.keys() if sub else []):
                    g[pre + k] = (lambda r=r, nk=nk, k=k: (r.get(nk) or {}).get(k))
                    s[pre + k] = (lambda v, r=r, nk=nk, k=k: r.setdefault(nk, {}).__setitem__(k, v))
            out.append(Proxy(g, s))
        return out
    return f


def array_rows(lst_fn, fields, keyf):
    def f(D):
        out = []
        for r in lst_fn(D):
            g = {fld: (lambda r=r, i=i: r[i] if i < len(r) else None) for i, fld in enumerate(fields)}
            g["key"] = (lambda r=r: keyf(r))
            s = {fld: (lambda v, r=r, i=i: r.__setitem__(i, v)) for i, fld in enumerate(fields)}
            out.append(Proxy(g, s))
        return out
    return f


RID = ("rid", "Row ID")

# Requests, Resources and Offers Tracker (layout agreed with Yos, 3 Dec 2026). Columns marked "calc"
# are formulas written once in the header row (ARRAYFORMULA) – the sync never reads or writes them.
REQ_COLS = [("ref", "Request ID"), ("date", "Date requested"), ("prov", "Province"), ("area", "Tikina / area"),
            ("name", "Place"), ("ftype", "Facility type"), ("requester", "Requester"), ("item", "Item"),
            ("qn", "Qty requested"), ("qu", "Unit"), ("req", "Request as reported"), ("qty", "Quantity as reported"),
            ("pop", "People"), ("hh", "Households"), ("pri", "Priority"), ("rstat", "Request status"),
            ("status", "Status note"), ("src", "Source"), ("notes", "Notes"), ("lat", "Latitude"), ("lon", "Longitude"),
            ("_dl", "Delivered", "calc"), ("_out", "Outstanding", "calc"), ("_prog", "Progress", "calc")]
RES_COLS = [("id", "Resource ID"), ("item", "Item"), ("res", "Description"), ("holder", "Holder / provider"),
            ("rtype", "Type"), ("qty", "Qty"), ("unit", "Unit"), ("loc", "Location"), ("div", "Division"),
            ("from", "Available from"), ("status", "Status"), ("cost", "Funding / cost (FJD)"),
            ("contact", "Contact agency"), ("note", "Notes"), ("src", "Source"),
            ("_com", "Committed", "calc"), ("_rem", "Remaining", "calc")]
DEL_COLS = [("id", "Delivery ID"), ("qref", "Request ID"), ("rid", "Resource ID"), ("to", "Place"), ("item", "Item"),
            ("qn", "Qty"), ("qu", "Unit"), ("appr", "Approved by"), ("dappr", "Date approved"), ("ddisp", "Dispatched"),
            ("means", "Means (truck, vessel…)"), ("ddel", "Delivered date"), ("status", "Status"),
            ("recv", "Received by / confirmation"), ("cost", "Cost (FJD)"), ("src", "Source"), ("purpose", "Details"),
            ("note", "Notes"), ("_div", "Division", "calc")]


def dcols(sp):
    """Columns the sync reads and writes (formula columns excluded; they are always last)."""
    return [c[:2] for c in sp["cols"] if len(c) < 3]


TABLES = {
 "matrix": {
  "title": "El Nino Cluster Matrix", "folder": "12sz8Mx1rlejVB5Kv7Uzg3_2bAlyCeHLX", "keys": ["mat"],
  "sheets": [{"name": label, "title": f"El Niño cluster and division matrix – {label}",
              "cols": [("key", "Cluster")] + [(d, d) for d in DIVS], "rows": matrix_rows(view),
              "key": "key", "widths": {"key": 22, **{d: 60 for d in DIVS}}} for view, label in VIEWS]},
 "comm": {
  "title": "Community Water Status - Combined", "folder": "1nYxJgcUhMBYUToT9w53gihWy56iZxl38", "keys": ["comm"],
  "sheets": [{"name": "Community water", "title": "Community water status",
              "cols": [("id", "Row ID"), ("division", "Division"), ("province", "Province"), ("tikina", "Tikina"),
                       ("district", "District"), ("community", "Community"), ("hh", "Households"), ("pop", "Population"),
                       ("pop_est", "Population estimated (FBOS)"), ("source", "Water source"), ("storage", "Storage"),
                       ("access", "Access"), ("status_raw", "Status as reported"), ("status", "Status (COP)"),
                       ("remarks", "Remarks"), ("note", "Note"), ("date", "Date"), ("lat", "Latitude"), ("lon", "Longitude"),
                       ("loc_match", "Location match")],
              "rows": lambda D: D["comm"], "key": "id", "append": lambda D: D["comm"], "newid": "c",
              "widths": {"community": 26, "remarks": 40, "note": 40, "status_raw": 22}}]},
 "req": {
  "title": "Requests, Resources and Offers Tracker", "folder": "1NWUS98gd-Qa8YxfGiIR4zzn_yJ-XAm3u", "keys": ["req", "res"],
  "extra_tabs": ["Tracker", "Lists"],
  "sheets": [
   *[{"name": dv, "title": f"Requests – {dv} Division (filled from the SitReps; correct here if needed)",
      "cols": REQ_COLS, "rows": (lambda D, dv=dv: [r for r in D["req"] if r.get("div") == dv]), "key": "ref",
      "append": lambda D: D["req"], "newid": "REQ-", "defaults": {"div": dv, "grp": "Open"},
      "widths": {"name": 30, "req": 24, "qty": 24, "notes": 36, "src": 30, "item": 20}}
     for dv in ["Western", "Northern", "Central", "Eastern"]],
   {"name": "Resources", "title": "Resources and offers (team updates this)",
    "cols": RES_COLS, "rows": lambda D: D["res"]["avail"], "key": "id", "append": lambda D: D["res"]["avail"], "newid": "RES-",
    "widths": {"res": 34, "holder": 26, "note": 36, "src": 28, "item": 20}},
   {"name": "Delivery", "title": "Deliveries – one row per dispatch, linked to a Request ID and a Resource ID (team updates this)",
    "cols": DEL_COLS, "rows": lambda D: D["res"]["asg"], "key": "id", "append": lambda D: D["res"]["asg"], "newid": "DEL-",
    "widths": {"to": 28, "purpose": 30, "note": 30, "src": 26, "item": 20}}]},
 "needs": {
  "title": "Priority Needs and Funding", "folder": "1jliGnlYn9gBPJBjUMPnO0vdu6m5U9Ciu", "keys": ["res"],
  "sheets": [
   {"name": "Needs", "title": "Donor priority needs and funding",
    "cols": [("id", "Row ID"), ("area", "Area"), ("item", "Need"), ("qty", "Quantity"), ("cost", "Cost (FJD)"),
             ("target", "Target"), ("fund", "Funding"), ("funded", "Funded (FJD)"), ("gap", "Gap (FJD)"), ("note", "Note"),
             ("src", "Source")],
    "rows": lambda D: D["res"]["needs"], "key": "id", "append": lambda D: D["res"]["needs"], "newid": "N-",
    "widths": {"item": 40, "target": 34, "note": 36}}]},
 "waf": {
  "title": "Water Carting - Land and Maritime", "folder": "1Vru-n9IbJs2npBBoka8IKIk6Cod40EIE", "keys": ["cart"],
  "sheets": [
   {"name": "Maritime (ArcGIS)", "title": "Maritime water carting (NDMO ArcGIS water carting layer)",
    "cols": [("fid", "FID"), ("loc", "Locality"), ("div", "Division"), ("v", "Vessel"), ("amt", "Amount (as entered)"),
             ("L", "Litres delivered"), ("jetty", "Jetty"), ("fac", "Facility"), ("status", "Status"), ("trips", "Trips"),
             ("lat", "Latitude"), ("lon", "Longitude")],
    "rows": lambda D: D["cart"]["mar"]["rows"], "key": "fid", "widths": {"loc": 30}},
   {"name": "Land carting by place", "title": "WAF land carting by place (approximate)",
    "cols": [RID, ("name", "Place"), ("log", "Name in WAF log"), ("lvl", "Location level"), ("kind", "Kind"),
             ("div", "Division"), ("st", "WAF station"), ("L", "Litres (total)"), ("L7", "Litres (last 7 days)"),
             ("trips", "Trips"), ("days", "Days served"), ("last", "Last delivery"), ("cls", "Class"),
             ("lat", "Latitude"), ("lon", "Longitude")],
    "rows": lambda D: D["cart"]["pts"], "key": "rid", "widths": {"name": 28, "log": 28}},
   {"name": "Unplaced by station", "title": "Land carting not placed on the map, by station",
    "cols": [("key", "Station"), ("n", "Deliveries"), ("L", "Litres")],
    "rows": array_rows(lambda D: D["cart"]["sum"]["unplaced"], ["key", "n", "L"], lambda r: r[0]), "key": "key"}]},
 "mrd": {
  "title": "MRD Boreholes - Reticulation Status and Deployment 1", "folder": "19FcktC2yhik1fePMa9AZv0lvlf8Bw1Z9",
  "keys": ["mrd", "bhdeploy", "retic"],
  "sheets": [
   {"name": "Borehole reticulation", "title": "MRD boreholes – reticulation status",
    "cols": [("id", "Row ID"), ("no", "No."), ("name", "Borehole / place"), ("bhno", "Borehole No."), ("yr", "Year"),
             ("prov", "Province"), ("div", "Division"), ("isl", "Island"), ("st", "Drilling result"), ("ret", "Reticulated"),
             ("cat", "Category"), ("retby", "Reticulation by"), ("pop", "Population"), ("hh", "Households"),
             ("wst", "Community water status"), ("near_name", "Nearest community"), ("near_status", "Its water status"),
             ("near_km", "Distance (km)"), ("rem", "Remarks"), ("posnote", "Position source"), ("lat", "Latitude"),
             ("lon", "Longitude")],
    "rows": flat_rows(lambda D: D["mrd"], {"near": "near_"}), "key": "id", "widths": {"name": 24, "cat": 34, "rem": 50}},
   {"name": "Deployment 1 sites", "title": "MRD Deployment 1 sites",
    "cols": [("no", "No."), ("site", "Site"), ("area", "Area (deployment list)"), ("priority", "Priority"), ("team", "Team"),
             ("date", "Date"), ("status", "Status"), ("reg_loc", "Register location"), ("reg_bh", "Borehole No."),
             ("reg_prov", "Province (register)"), ("reg_div", "Division"), ("reg_retic", "Reticulation"),
             ("reg_pump", "Pump test"), ("reg_depth", "Depth (m)"), ("reg_q", "Discharge (L/s)"), ("reg_yr", "Drilled"),
             ("note", "Note"), ("flag", "To confirm"), ("lat", "Latitude"), ("lon", "Longitude")],
    "rows": flat_rows(lambda D: D["bhdeploy"]["sites"], {"reg": "reg_"}), "key": "no",
    "widths": {"site": 26, "status": 22, "note": 44, "flag": 40}},
   {"name": "Deployment 1 teams", "title": "MRD Deployment 1 teams",
    "cols": [("team", "Team"), ("site", "Site"), ("date", "Date"), ("people", "People"), ("mrd", "MRD"), ("rfmf", "RFMF"),
             ("waf", "WAF"), ("vehicles", "4WD"), ("equipment", "Equipment")],
    "rows": lambda D: D["bhdeploy"]["teams"], "key": "team", "append": lambda D: D["bhdeploy"]["teams"],
    "widths": {"site": 26, "equipment": 34}}]},
 "media": {
  "title": "El Nino Media Monitoring", "folder": "1fBM-KBPNPuATIRiKPhT3Py6asjA6hu8y", "keys": ["media", "fire"],
  "sheets": [
   {"name": "Media", "title": "Media monitoring (unverified)",
    "cols": [RID, ("date", "Date"), ("div", "Division"), ("loc", "Location"), ("outlet", "Outlet"),
             ("sent", "Sentiment (positive / neutral / negative)"), ("sentLabel", "Sentiment label"),
             ("headline", "Headline"), ("text", "Summary"), ("url", "Link")],
    "rows": lambda D: D["media"], "key": "rid", "append": lambda D: D["media"], "newid": "M",
    "widths": {"headline": 34, "text": 60, "url": 30}},
   {"name": "Fires", "title": "Fire reports in the media (unverified)",
    "cols": [RID, ("date", "Date"), ("loc", "Location"), ("outlet", "Outlet"), ("type", "Type"), ("headline", "Headline"),
             ("text", "Summary"), ("url", "Link")],
    "rows": lambda D: D["fire"], "key": "rid", "append": lambda D: D["fire"], "newid": "F", "widths": {"text": 60}}]},
 "assess": {
  "title": "Joint Assessment Progress", "folder": "1zFXIx7WcMrlXlQncE1S5aV49ArWRk0D9", "keys": ["assess"],
  "sheets": [
   {"name": "Progress", "title": "Joint multisectoral assessment – progress against the target list",
    "cols": [("key", "Row ID"), ("div", "Division"), ("area", "Target area"), ("target", "Target communities"),
             ("done", "Assessed"), ("ws", "Water sources"), ("hh", "Households")],
    "rows": array_rows(lambda D: D["assess"]["prog"], ["div", "area", "target", "done", "ws", "hh"],
                       lambda r: f"{r[0]} | {r[1]}"), "key": "key", "widths": {"key": 30, "area": 22}},
   {"name": "Assessed places", "title": "Assessed places (KoBo field data, not validated)",
    "cols": [RID, ("name", "Place"), ("div", "Division"), ("area", "Area"), ("tik", "Tikina"), ("forms", "Forms"),
             ("days", "Safe water left"), ("alt", "Other safe source"), ("pop", "Population"), ("hh", "Households"),
             ("d1", "First form"), ("d2", "Last form"), ("lat", "Latitude"), ("lon", "Longitude")],
    "rows": lambda D: D["assess"]["pts"], "key": "rid", "widths": {"name": 28, "days": 18}}]},
}

HEADER_ROW = 3  # row 1 title, row 2 note, row 3 headers, data from row 4
NOTE = ("Kept in step with the El Niño Response COP twice a day. Edit cells here and the next update "
        "carries them into the dashboard. Leave Row ID / Ref as they are; for a new row leave it blank.")


def sheet_title(sp, D, stamp):
    return f"{sp['title']} – COP {stamp}"

# ----------------------------------------------------------------------------- export (xlsx)

def cmd_export(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    D = read_D()
    os.makedirs(a.out, exist_ok=True)
    tabs = list(TABLES) if a.tables in (None, "all") else a.tables.split(",")
    man = []
    for t in tabs:
        T = TABLES[t]
        wb = Workbook()
        wb.remove(wb.active)
        for sp in T["sheets"]:
            ws = wb.create_sheet(sp["name"][:31])
            ws.append([sheet_title(sp, D, a.stamp)])
            ws["A1"].font = Font(bold=True, size=12)
            ws.append([NOTE])
            ws["A2"].font = Font(italic=True, color="555555")
            ws.append([c[1] for c in sp["cols"]])
            for c in ws[HEADER_ROW]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3A5F")
                c.alignment = Alignment(wrap_text=True, vertical="top")
            for r in sp["rows"](D):
                ws.append([cellval(r.get(k)) for k, _ in dcols(sp)])
            for i, (k, *_) in enumerate(sp["cols"], 1):
                ws.column_dimensions[get_column_letter(i)].width = sp.get("widths", {}).get(k, 16)
            for row in ws.iter_rows(min_row=HEADER_ROW + 1):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    if isinstance(c.value, str):
                        c.number_format = "@"
            ws.freeze_panes = f"A{HEADER_ROW + 1}"
        if "extra_tabs" in T:
            info = build_tracker_tab(wb, a.stamp)
            build_lists_tab(wb)
            print("tracker", info, file=sys.stderr)
        title = f"{T['title']} - {a.stamp}"
        path = os.path.abspath(os.path.join(a.out, title + ".xlsx"))
        wb.save(path)
        man.append({"table": t, "title": title, "folder": T["folder"], "path": path})
    json.dump(man, open(os.path.join(a.out, "manifest.json"), "w"), indent=1)
    print(json.dumps(man, indent=1))


# ----------------------------------------------------------------------------- tracker extras (req table)

TRK_DIVS = ["Western", "Northern", "Central", "Eastern"]


def tracker_lists_rows():
    from tracker_migrate import ITEMS, UNIT, REQ_STATUS, DEL_STATUS, RES_TYPE, RES_STATUS, PRIORITY
    cols = [ITEMS, [UNIT[i] for i in ITEMS], REQ_STATUS, DEL_STATUS, RES_TYPE, RES_STATUS, PRIORITY]
    head = ["Item", "Unit", "Request status", "Delivery status", "Resource type", "Resource status", "Priority",
            "Request ID (all divisions)", "Division", "Resource ID"]
    n = max(len(c) for c in cols)
    rows = [head] + [[(c[i] if i < len(c) else None) for c in cols] for i in range(n)]
    return rows


def build_tracker_tab(wb, stamp):
    from openpyxl.styles import Font, PatternFill, Alignment
    from tracker_migrate import ITEMS, UNIT
    ws = wb.create_sheet("Tracker")
    ws.append([f"Requests, resources and deliveries – summary (formulas only; do not type here) – COP {stamp}"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["Requested = open quantities on the division tabs (Cancelled, Duplicate, Closed and Delivered (reported) left out). Available = Remaining on the "
               "Resources tab. Delivered = Delivery rows with status Delivered. Requests with no number count under "
               "'Qty to confirm' and are not in the totals."])
    ws.append([])
    hdr = ["Division", "Item", "Unit", "Requested", "Requests", "Qty to confirm", "Available", "Delivered",
           "Gap: requested − available", "Gap: requested − delivered"]
    ws.append(hdr)
    N = ""  # open-ended ranges (Google Sheets)
    r = 5
    first = r
    for dv in TRK_DIVS + ["All divisions"]:
        for it in ITEMS:
            if dv == "All divisions":
                rng = lambda col: "+".join(f"SUM({x}{col})" for x in [])  # unused
                req = "=" + "+".join(f"SUMIFS({d}!$I$4:$I${N},{d}!$H$4:$H${N},$B{r},{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")" for d in TRK_DIVS)
                cnt = "=" + "+".join(f"COUNTIFS({d}!$H$4:$H${N},$B{r},{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")" for d in TRK_DIVS)
                tbc = "=" + "+".join(f"COUNTIFS({d}!$H$4:$H${N},$B{r},{d}!$I$4:$I${N},\"\",{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")" for d in TRK_DIVS)
                av = f"=SUMIFS(Resources!$Q$4:$Q${N},Resources!$B$4:$B${N},$B{r})"
                dl = f"=SUMIFS(Delivery!$F$4:$F${N},Delivery!$E$4:$E${N},$B{r},Delivery!$M$4:$M${N},\"Delivered\")"
            else:
                d = dv
                req = f"=SUMIFS({d}!$I$4:$I${N},{d}!$H$4:$H${N},$B{r},{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")"
                cnt = f"=COUNTIFS({d}!$H$4:$H${N},$B{r},{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")"
                tbc = f"=COUNTIFS({d}!$H$4:$H${N},$B{r},{d}!$I$4:$I${N},\"\",{d}!$P$4:$P${N},\"<>Cancelled\",{d}!$P$4:$P${N},\"<>Duplicate\",{d}!$P$4:$P${N},\"<>Closed\",{d}!$P$4:$P${N},\"<>Delivered (reported)\")"
                av = f"=SUMIFS(Resources!$Q$4:$Q${N},Resources!$B$4:$B${N},$B{r},Resources!$I$4:$I${N},$A{r})"
                dl = f"=SUMIFS(Delivery!$F$4:$F${N},Delivery!$E$4:$E${N},$B{r},Delivery!$S$4:$S${N},$A{r},Delivery!$M$4:$M${N},\"Delivered\")"
            ws.append([dv, it, UNIT[it], req, cnt, tbc, av, dl, f"=D{r}-G{r}", f"=D{r}-H{r}"])
            r += 1
    last = r - 1
    r += 1
    ws.cell(r, 1, "Flags").font = Font(bold=True)
    r += 1
    flags = [
        ("Requests with quantity to confirm", "=" + "+".join(f"COUNTIFS({d}!$A$4:$A${N},\"<>\",{d}!$I$4:$I${N},\"\")" for d in TRK_DIVS)),
        ("Requests not started (nothing planned or delivered)", "=" + "+".join(f"COUNTIF({d}!$X$4:$X${N},\"Not started\")" for d in TRK_DIVS)),
        ("Deliveries with no or unknown Request ID", f"=COUNTIF(Delivery!$S$4:$S${N},\"Request ID not found\")+COUNTIF(Delivery!$S$4:$S${N},\"no Request ID\")"),
        ("Deliveries with an unknown Resource ID", f"=SUMPRODUCT((Delivery!$C$4:$C${N}<>\"\")*ISNA(MATCH(Delivery!$C$4:$C${N},Resources!$A$4:$A${N},0)))"),
        ("Resources with quantity to confirm", f"=COUNTIF(Resources!$Q$4:$Q${N},\"to confirm\")"),
    ]
    for lab, f in flags:
        ws.cell(r, 1, lab)
        ws.cell(r, 4, f)
        r += 1
    r += 1
    ws.cell(r, 1, "By request (all divisions)").font = Font(bold=True)
    r += 1
    byreq_hdr = r
    for i, h in enumerate(["Request ID", "Date requested", "Place", "Item", "Requested", "Unit", "Delivered",
                           "Outstanding", "Progress", "Request status", "Division"], 1):
        ws.cell(r, i, h)
    for row in (4, byreq_hdr):
        for c in ws[row]:
            if c.value:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3A5F")
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHIJK", [16, 22, 10, 12, 10, 12, 12, 12, 16, 16, 12]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    return {"byreq_row": byreq_hdr + 1}


def build_lists_tab(wb):
    ws = wb.create_sheet("Lists")
    for row in tracker_lists_rows():
        ws.append(row)


def tracker_formulas(sheet_ids, byreq_row):
    """update_spreadsheet requests: header ARRAYFORMULAs, Lists helpers, by-request QUERY, dropdowns, protection."""
    def cellf(sheet, row, col, f):  # row/col 0-based
        return {"updateCells": {"start": {"sheetId": sheet_ids[sheet], "rowIndex": row, "columnIndex": col},
                                "rows": [{"values": [{"userEnteredValue": {"formulaValue": f}}]}],
                                "fields": "userEnteredValue"}}
    req = []
    for d in TRK_DIVS:
        req.append(cellf(d, 2, 21, '={"Delivered";ARRAYFORMULA(IF(A4:A="","",SUMIFS(Delivery!F$4:F,Delivery!B$4:B,A4:A,Delivery!M$4:M,"Delivered")))}'))
        req.append(cellf(d, 2, 22, '={"Outstanding";ARRAYFORMULA(IF(A4:A="","",IF(REGEXMATCH(P4:P&"","Cancelled|Duplicate|Closed|Delivered \\(reported\\)"),0,IF(I4:I="","qty to confirm",IF(I4:I-V4:V<0,0,I4:I-V4:V)))))}'))
        req.append(cellf(d, 2, 23, '={"Progress";ARRAYFORMULA(IF(A4:A="","",IF(REGEXMATCH(P4:P&"","Cancelled|Duplicate|Closed|Delivered \\(reported\\)"),P4:P,IF(V4:V>0,IF(I4:I="","Part delivered (qty to confirm)",IF(V4:V>=I4:I,"Delivered","Part delivered")),IF(COUNTIFS(Delivery!B$4:B,A4:A,Delivery!M$4:M,"Planned")+COUNTIFS(Delivery!B$4:B,A4:A,Delivery!M$4:M,"Dispatched")>0,"Planned / dispatched","Not started")))))}'))
    req.append(cellf("Resources", 2, 15, '={"Committed";ARRAYFORMULA(IF(A4:A="","",SUMIFS(Delivery!F$4:F,Delivery!C$4:C,A4:A,Delivery!E$4:E,B4:B,Delivery!M$4:M,"<>Cancelled")))}'))
    req.append(cellf("Resources", 2, 16, '={"Remaining";ARRAYFORMULA(IF(A4:A="","",IF(F4:F="","to confirm",IF(F4:F-P4:P<0,0,F4:F-P4:P))))}'))
    req.append(cellf("Delivery", 2, 18, '={"Division";ARRAYFORMULA(IF(A4:A="","",IF(B4:B="","no Request ID",IFERROR(VLOOKUP(B4:B,Lists!$H$2:$I,2,FALSE),"Request ID not found"))))}'))
    stack = ";".join(f'IFERROR(FILTER({{{d}!A4:A,IF(LEN({d}!A4:A),"{d}","")}},{d}!A4:A<>""),{{"",""}})' for d in TRK_DIVS)
    req.append(cellf("Lists", 1, 7, "={" + stack + "}"))
    req.append(cellf("Lists", 1, 9, '=IFERROR(FILTER(Resources!A4:A,Resources!A4:A<>""),"")'))
    q = ";".join(f'IFERROR(FILTER({{{d}!A4:X,IF(LEN({d}!A4:A),"{d}","")}},{d}!A4:A<>""),{{"","","","","","","","","","","","","","","","","","","","","","","","",""}})' for d in TRK_DIVS)
    req.append(cellf("Tracker", byreq_row - 1, 0, '=QUERY({' + q + '},"select Col1,Col2,Col5,Col8,Col9,Col10,Col22,Col23,Col24,Col16,Col25 where Col1 is not null",0)'))

    def dv(sheet, col, ref, c1=None):
        return {"setDataValidation": {"range": {"sheetId": sheet_ids[sheet], "startRowIndex": 3, "endRowIndex": 1000,
                                                "startColumnIndex": col, "endColumnIndex": col + 1},
                                      "rule": {"condition": {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": ref}]},
                                               "strict": False, "showCustomUi": True}}}
    for d in TRK_DIVS:
        req += [dv(d, 7, "=Lists!$A$2:$A$13"), dv(d, 14, "=Lists!$G$2:$G$4"), dv(d, 15, "=Lists!$C$2:$C$7")]
    req += [dv("Resources", 1, "=Lists!$A$2:$A$13"), dv("Resources", 4, "=Lists!$E$2:$E$5"), dv("Resources", 10, "=Lists!$F$2:$F$7")]
    req += [dv("Delivery", 1, "=Lists!$H$2:$H"), dv("Delivery", 2, "=Lists!$J$2:$J"), dv("Delivery", 4, "=Lists!$A$2:$A$13"),
            dv("Delivery", 12, "=Lists!$D$2:$D$5")]

    def prot(sheet, desc, rng=None):
        r = {"sheetId": sheet_ids[sheet]}
        if rng:
            r.update(rng)
        return {"addProtectedRange": {"protectedRange": {"range": r, "description": desc, "warningOnly": True}}}
    for d in TRK_DIVS:
        req.append(prot(d, "Filled automatically from the SitReps – change only to correct a request"))
    req.append(prot("Tracker", "Formulas only"))
    req.append(prot("Lists", "Dropdown lists and helper formulas"))
    for sh, c0 in (("Resources", 15), ("Delivery", 18)):
        req.append(prot(sh, "Header row and formulas", {"startRowIndex": 0, "endRowIndex": 3}))
        req.append(prot(sh, "Formula columns", {"startRowIndex": 3, "startColumnIndex": c0}))
    return req


def cmd_formulas(a):
    ids = json.load(open(a.sheet_ids))
    print(json.dumps(tracker_formulas(ids, a.byreq_row), ensure_ascii=False))

# ----------------------------------------------------------------------------- sheet reading

def load_values(arg):
    """SheetName=path pairs -> {SheetName: [[...], ...]} (get_values results)."""
    out = {}
    for pair in arg or []:
        name, path = pair.split("=", 1) if "=" in pair else (None, pair)
        j = json.load(open(path, encoding="utf-8"))
        if isinstance(j, list) and j and isinstance(j[0], dict) and "text" in j[0]:
            j = json.loads(j[0]["text"])  # saved MCP content block
        if isinstance(j, dict) and "content" in j and isinstance(j["content"], dict):
            j = j["content"]
        if isinstance(j, dict) and "sheets" in j:  # get_spreadsheet with grid data: every sheet
            for sh in j["sheets"]:
                title = sh.get("properties", {}).get("title")
                rows = []
                for d in sh.get("data", []) or []:
                    for rd in d.get("rowData", []) or []:
                        rows.append([c.get("formattedValue", "") for c in rd.get("values", []) or []])
                out[title] = rows
        else:
            out[name] = j.get("values", [])
    return out


def sheet_records(sp, values):
    """Read the sheet into {key: {field: value}}, new rows and the row number of each key."""
    hdr = values[HEADER_ROW - 1] if len(values) >= HEADER_ROW else []
    lab2f = {c[1]: c[0] for c in sp["cols"]}
    colf = [lab2f.get(str(h).strip()) for h in hdr]
    keyf = sp["key"]
    recs, rownum, new = {}, {}, []
    for n, row in enumerate(values[HEADER_ROW:], HEADER_ROW + 1):
        d = {f: (row[i] if i < len(row) else "") for i, f in enumerate(colf) if f}
        if not any(str(v).strip() for v in d.values()):
            continue
        k = str(d.get(keyf, "")).strip()
        if k == "":
            new.append((n, d))
        else:
            recs[k] = d
            rownum[k] = n
    return recs, rownum, new, colf


def keystr(v):
    v = cellval(v)
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()

# ----------------------------------------------------------------------------- pull

def cmd_pull(a):
    st = json.load(open(STATE))
    T = TABLES[a.table]
    vals = load_values(a.values)
    base_commit = st["tables"][a.table].get("pushed_commit")
    Db = D_at(base_commit) if base_commit else None
    D = read_D()
    report = {"table": a.table, "edits": [], "new_rows": [], "missing_rows": [], "conflicts": [], "skipped": []}
    for sp in T["sheets"]:
        if sp["name"] not in vals:
            continue
        recs, rownum, new, colf = sheet_records(sp, vals[sp["name"]])
        base = {keystr(r.get(sp["key"])): r for r in sp["rows"](Db)} if Db else {}
        cur = {keystr(r.get(sp["key"])): r for r in sp["rows"](D)}
        fields = [f for f, _ in dcols(sp) if f != sp["key"] and f in colf]
        for k, srow in recs.items():
            b, c = base.get(k), cur.get(k)
            if c is None:
                report["skipped"].append({"sheet": sp["name"], "key": k, "why": "row not in the dashboard"})
                continue
            for f in fields:
                sv = srow.get(f, "")
                bv = b.get(f) if b is not None else c.get(f)
                if norm(sv) == norm(bv):
                    continue  # not edited by hand
                cv = c.get(f)
                newv = parse_like(sv, bv if bv is not None else cv)
                if b is not None and norm(cv) != norm(bv) and norm(cv) != norm(sv):
                    report["conflicts"].append({"sheet": sp["name"], "key": k, "field": f, "sheet_value": sv,
                                                "dashboard_value": cellval(cv), "applied": "sheet"})
                if put(c, f, newv):
                    report["edits"].append({"sheet": sp["name"], "key": k, "field": f,
                                            "old": cellval(bv), "new": cellval(newv)})
                else:
                    report["skipped"].append({"sheet": sp["name"], "key": k, "field": f, "why": "structured field"})
        for k in base:
            if k not in recs:
                report["missing_rows"].append({"sheet": sp["name"], "key": k})
        for n, d in new:
            if "append" not in sp:
                report["skipped"].append({"sheet": sp["name"], "row": n, "why": "new rows not taken for this sheet"})
                continue
            lst = sp["append"](D)
            rec = {f: parse_like(d.get(f, ""), None) for f in fields}
            rec.update({k: v for k, v in sp.get("defaults", {}).items() if not rec.get(k)})
            pre = sp.get("newid")
            if pre:
                nums = [int(m.group(1)) for r in lst for m in [re.match(re.escape(pre) + r"(\d+)$", str(r.get(sp["key"], "")))] if m]
                width = 4 if pre in ("REQ-", "M", "F", "RES-", "DEL-") else 1
                rec[sp["key"]] = f"{pre}{(max(nums) + 1 if nums else 1):0{width}d}"
            else:
                rec[sp["key"]] = keystr(d.get(sp["key"])) or f"new{len(lst) + 1}"
            if sp.get("newid") == "REQ-":
                rec["id"] = "q" + str(max([int(x["id"][1:]) for x in lst if re.match(r"q\d+$", str(x.get("id", "")))] or [0]) + 1)
                rec.setdefault("grp", "Open")
            rec["src"] = rec.get("src") or f"Entered in the IM sheet (row {n})"
            lst.append(rec)
            report["new_rows"].append({"sheet": sp["name"], "row": n, "key": rec[sp["key"]], "values": {k: cellval(v) for k, v in rec.items() if v not in (None, "")}})
    if not a.dry:
        write_D(D)
    print(json.dumps(report, ensure_ascii=False, indent=1))

# ----------------------------------------------------------------------------- push

def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def qsheet(name):
    return "'" + name.replace("'", "''") + "'"


def cmd_push(a):
    T = TABLES[a.table]
    vals = load_values(a.values)
    D = read_D()
    ops = {"table": a.table, "updates": [], "appends": [], "orphans": [], "rebuild": []}
    for sp in T["sheets"]:
        values = vals.get(sp["name"])
        if values is None:
            ops["rebuild"].append({"sheet": sp["name"], "why": "sheet not read / missing"})
            continue
        labels = [c[1] for c in sp["cols"]]
        hdr = [str(h).strip() for h in (values[HEADER_ROW - 1] if len(values) >= HEADER_ROW else [])]
        if hdr[:len(labels)] != labels:
            ops["rebuild"].append({"sheet": sp["name"], "why": "columns differ", "sheet_header": hdr, "expected": labels})
            continue
        q = qsheet(sp["name"])
        t = sheet_title(sp, D, a.stamp)
        if (values[0][0] if values and values[0] else "") != t:
            ops["updates"].append({"range": f"{q}!A1", "values": [[t]]})
        recs, rownum, new, colf = sheet_records(sp, values)
        rows = sp["rows"](D)
        seen = set()
        appends = []
        for r in rows:
            k = keystr(r.get(sp["key"]))
            seen.add(k)
            want = [cellval(r.get(f)) for f, _ in dcols(sp)]
            if k not in recs:
                appends.append(want)
                continue
            have = recs[k]
            diff = [i for i, (f, _) in enumerate(dcols(sp)) if norm(have.get(f, "")) != norm(want[i])]
            if diff:
                i0, i1 = min(diff), max(diff)
                ops["updates"].append({"range": f"{q}!{col_letter(i0 + 1)}{rownum[k]}:{col_letter(i1 + 1)}{rownum[k]}",
                                       "values": [want[i0:i1 + 1]]})
        for k in recs:
            if k not in seen:
                ops["orphans"].append({"sheet": sp["name"], "key": k, "row": rownum[k]})
        if new:
            ops["orphans"] += [{"sheet": sp["name"], "row": n, "why": "row without Row ID left in the sheet"} for n, _ in new]
        if appends:
            last = max([HEADER_ROW] + list(rownum.values()) + [n for n, _ in new])
            ops["appends"].append({"range": f"{q}!A{last + 1}:{col_letter(len(dcols(sp)))}{last + len(appends)}",
                                   "values": appends})
    ops["n_cells"] = sum(len(u["values"][0]) for u in ops["updates"]) + sum(len(x["values"]) * len(x["values"][0]) for x in ops["appends"])
    print(json.dumps(ops, ensure_ascii=False, indent=1))

# ----------------------------------------------------------------------------- mark

def cmd_mark(a):
    st = json.load(open(STATE))
    tabs = list(TABLES) if a.tables == "all" else a.tables.split(",")
    for t in tabs:
        st["tables"][t]["pushed_commit"] = a.commit
        if a.stamp:
            st["tables"][t]["stamp"] = a.stamp
    json.dump(st, open(STATE, "w"), indent=1, ensure_ascii=False)
    print("marked", tabs, a.commit)


def cmd_changed(a):
    """Tables whose dashboard data differ from what was last pushed to their sheet."""
    st = json.load(open(STATE))
    D = read_D()
    cache, out = {}, []
    for t, T in TABLES.items():
        c = st["tables"][t].get("pushed_commit")
        if not c:
            out.append(t)
            continue
        if c not in cache:
            cache[c] = D_at(c)
        if any(D.get(k) != cache[c].get(k) for k in T["keys"]):
            out.append(t)
    print(",".join(out))


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("export"); e.add_argument("--stamp", required=True); e.add_argument("--out", required=True); e.add_argument("--tables")
    p = sub.add_parser("pull"); p.add_argument("--table", required=True); p.add_argument("--values", nargs="+"); p.add_argument("--dry", action="store_true")
    u = sub.add_parser("push"); u.add_argument("--table", required=True); u.add_argument("--stamp", required=True); u.add_argument("--values", nargs="+")
    m = sub.add_parser("mark"); m.add_argument("--tables", default="all"); m.add_argument("--commit", required=True); m.add_argument("--stamp")
    sub.add_parser("changed")
    f = sub.add_parser("formulas"); f.add_argument("--sheet-ids", required=True); f.add_argument("--byreq-row", type=int, required=True)
    a = ap.parse_args()
    {"export": cmd_export, "pull": cmd_pull, "push": cmd_push, "mark": cmd_mark, "changed": cmd_changed, "formulas": cmd_formulas}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
