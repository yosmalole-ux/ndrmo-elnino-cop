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
  "sheets": [
   {"name": "Requests", "title": "Requests",
    "cols": [("ref", "Ref"), ("div", "Division"), ("prov", "Province"), ("area", "Area"), ("name", "Place / requester"),
             ("ftype", "Facility type"), ("req", "Request"), ("qty", "Quantity"), ("L", "Litres"), ("pop", "Population"),
             ("hh", "Households"), ("date", "Date"), ("status", "Status"), ("esc", "Escalated"), ("escd", "Escalated on"),
             ("dec", "Decision"), ("own", "Owner"), ("notes", "Notes"), ("src", "Source"), ("oref", "Original ref"),
             ("lat", "Latitude"), ("lon", "Longitude")],
    "rows": lambda D: D["req"], "key": "ref", "append": lambda D: D["req"], "newid": "REQ-",
    "widths": {"name": 34, "notes": 40, "src": 30, "own": 24}},
   {"name": "Resources and offers", "title": "Resources and offers",
    "cols": [("id", "Row ID"), ("cat", "Category"), ("res", "Resource"), ("holder", "Holder"), ("qty", "Quantity"),
             ("unit", "Unit"), ("cap", "Capacity"), ("listed", "As listed"), ("loc", "Location"), ("div", "Division"),
             ("cost", "Cost"), ("type", "Type"), ("status", "Status"), ("note", "Note"), ("src", "Source")],
    "rows": lambda D: D["res"]["avail"], "key": "id", "append": lambda D: D["res"]["avail"], "newid": "R-",
    "widths": {"res": 34, "holder": 26, "note": 40, "src": 30}},
   {"name": "Matches", "title": "Matches (resource to request)",
    "cols": [("id", "Row ID"), ("date", "Date"), ("qref", "Request ref"), ("to", "To"), ("div", "Division"),
             ("res", "Resource"), ("holder", "Holder"), ("qty", "Quantity"), ("unit", "Unit"), ("purpose", "Purpose"),
             ("by", "Requested by"), ("appr", "Approved by"), ("dappr", "Approved on"), ("ddisp", "Dispatched"),
             ("status", "Status"), ("ddel", "Delivered"), ("cost", "Cost"), ("src", "Source"), ("note", "Note")],
    "rows": lambda D: D["res"]["asg"], "key": "id", "append": lambda D: D["res"]["asg"], "newid": "A-"},
   {"name": "Needs", "title": "Needs and funding",
    "cols": [("id", "Row ID"), ("area", "Area"), ("item", "Item"), ("qty", "Quantity"), ("cost", "Cost"),
             ("target", "Target"), ("fund", "Funding"), ("funded", "Funded"), ("gap", "Gap"), ("note", "Note"),
             ("src", "Source")],
    "rows": lambda D: D["res"]["needs"], "key": "id", "append": lambda D: D["res"]["needs"], "newid": "N-",
    "widths": {"item": 34, "note": 40}}]},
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
                ws.append([cellval(r.get(k)) for k, _ in sp["cols"]])
            for i, (k, _) in enumerate(sp["cols"], 1):
                ws.column_dimensions[get_column_letter(i)].width = sp.get("widths", {}).get(k, 16)
            for row in ws.iter_rows(min_row=HEADER_ROW + 1):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    if isinstance(c.value, str):
                        c.number_format = "@"
            ws.freeze_panes = f"A{HEADER_ROW + 1}"
        title = f"{T['title']} - {a.stamp}"
        path = os.path.abspath(os.path.join(a.out, title + ".xlsx"))
        wb.save(path)
        man.append({"table": t, "title": title, "folder": T["folder"], "path": path})
    json.dump(man, open(os.path.join(a.out, "manifest.json"), "w"), indent=1)
    print(json.dumps(man, indent=1))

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
    lab2f = {lab: f for f, lab in sp["cols"]}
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
        fields = [f for f, _ in sp["cols"] if f != sp["key"] and f in colf]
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
            pre = sp.get("newid")
            if pre:
                nums = [int(m.group(1)) for r in lst for m in [re.match(re.escape(pre) + r"(\d+)$", str(r.get(sp["key"], "")))] if m]
                width = 4 if pre in ("REQ-", "M", "F") else 1
                rec[sp["key"]] = f"{pre}{(max(nums) + 1 if nums else 1):0{width}d}"
            else:
                rec[sp["key"]] = keystr(d.get(sp["key"])) or f"new{len(lst) + 1}"
            if a.table == "req" and sp["name"] == "Requests":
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
        labels = [lab for _, lab in sp["cols"]]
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
            want = [cellval(r.get(f)) for f, _ in sp["cols"]]
            if k not in recs:
                appends.append(want)
                continue
            have = recs[k]
            diff = [i for i, (f, _) in enumerate(sp["cols"]) if norm(have.get(f, "")) != norm(want[i])]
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
            ops["appends"].append({"range": f"{q}!A{last + 1}:{col_letter(len(sp['cols']))}{last + len(appends)}",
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
    a = ap.parse_args()
    {"export": cmd_export, "pull": cmd_pull, "push": cmd_push, "mark": cmd_mark, "changed": cmd_changed}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
