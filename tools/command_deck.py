#!/usr/bin/env python3
"""NEOC command briefing deck (.pptx) refreshed from the COP data – one new dated file each morning.

Agreed with Yos, 6 Dec 2026: after the morning COP update, take the newest deck in Drive folder
07 NEOC › Command Briefing as the base (so slides and edits the team added are kept), refresh the
slides that come from the COP, and save the result as a NEW file
"NEOC Command Briefing - IAP <no> Progress - <D Mon YYYY>.pptx" in the same folder.

Inputs
  index.html                      the COP (D.cmd, D.req, D.res …) – run from the repo root
  --base   <deck.pptx>            newest deck downloaded from the Command Briefing folder
  --tracker <get_values json>     saved result of get_values 'Tracker'!A4:H96 on the Requests,
                                  Resources and Offers Tracker (same figures the COP summary uses)
  --notes  <json>   (optional)    headline lines written by the run, keyed by slide title prefix:
                                  {"Highlights": "<line under the title>", "Open requests": "...",
                                   "obj": {"1": "<one-line summary>", ...}, "latest": {"1.1a": "<short>"}}
  --date   "6 December 2026"      long date for the title slide
  --out    <deck.pptx>

Slides are found by their title (first line of the title placeholder), not by position, so the team can
add, move or delete slides. Slides refreshed:
  title · Highlights · Open requests · Open requests · by item and division · IAP <n>: mission and
  objective status · Objective 1 · Safe water: national delivery (tiles and bullets; the station chart is
  left as it is) · Objective 1 · Safe water: by division · Objective 1 · IAP <n> actions ·
  Objective 1 · Safe water: gaps against requests · Objective 3 · … · Objectives 4 and 5 · … (bullets) ·
  Objective 6 · … · Decisions and the next 72 hours.
Everything else (boreholes, desalination, assessment, surge plan, pictures) is left untouched.
Prints a JSON report: slides refreshed, slides not found, slides left as they are.
"""
import argparse, copy, json, re, sys, datetime
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor

sys.path.insert(0, __import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from im_sync import read_D

DIVS = ["Western", "Northern", "Central", "Eastern"]
RATING_RGB = {"Off track": "C0392B", "At risk": "C97A10", "On track": "2E7D4F", "Done": "2E7D4F"}
RAG_RGB = {"RED": "C0392B", "AMBER": "C97A10", "GREEN": "2E7D4F"}
ITEM_LABEL = {
    "Water carting (L)": ("Water carting", "L"), "Tank 5,000 L": ("Water tanks 5,000 L", "tanks"),
    "Tank 10,000 L": ("Water tanks 10,000 L", "tanks"), "Bottled water (cartons)": ("Bottled water", "cartons"),
    "Fuel (L)": ("Fuel", "L"), "Borehole / pump": ("Boreholes and pumps", "units"),
    "Collapsible container": ("Collapsible containers", "pieces"), "Purification tablets": ("Purification tablets", "tablets"),
    "Hygiene kit": ("Hygiene kits", "kits"), "Funds (FJD)": ("Funds", "FJD"), "Vehicle": ("Vehicles", "vehicles"),
}
REPORT = {"refreshed": [], "not_found": [], "left": [], "warnings": []}
TOUCHED = set()


# ------------------------------------------------------------------ helpers
def num(v):
    if v in (None, "", "–"):
        return 0.0
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


def fmt(v, dash=True):
    if v is None or (dash and abs(v) < 1e-9):
        return "–"
    s = f"{abs(v):,.0f}"
    return f"({s})" if v < 0 else s


def ml(v):
    return f"{v / 1e6:,.2f} ML"


def short_date(iso):
    d = datetime.date.fromisoformat(iso)
    return f"{d.day} {d.strftime('%b')}"


def title_of(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.has_text_frame and sh.text_frame.text.strip():
            return sh.text_frame.text.strip().split("\n")[0]
    return ""


def find(prs, prefix):
    for s in prs.slides:
        t = title_of(s)
        if re.match(prefix, t):
            TOUCHED.add(id(s))
            return s
    REPORT["not_found"].append(prefix)
    return None


def text_shapes(slide):
    return [sh for sh in slide.shapes if sh.has_text_frame and not sh.is_placeholder]


def by_text(slide, pattern):
    for sh in text_shapes(slide):
        if re.search(pattern, sh.text_frame.text):
            return sh
    return None


def set_runs(para, parts):
    """parts: [(text, bold)] – reuse the paragraph's existing runs' formatting (bold run / plain run)."""
    runs = list(para.runs)
    bold_r = next((r for r in runs if r.font.bold), runs[0] if runs else None)
    plain_r = next((r for r in runs if not r.font.bold), runs[-1] if runs else None)
    protos = {True: copy.deepcopy(bold_r._r) if bold_r is not None else None,
              False: copy.deepcopy(plain_r._r) if plain_r is not None else None}
    for r in runs:
        para._p.remove(r._r)
    end = para._p.find('{http://schemas.openxmlformats.org/drawingml/2006/main}endParaRPr')
    for txt, b in parts:
        if not txt:
            continue
        proto = protos[b] if protos[b] is not None else protos[not b]
        el = copy.deepcopy(proto)
        if end is not None:
            end.addprevious(el)
        else:
            para._p.append(el)
        from pptx.text.text import _Run
        _Run(el, para).text = txt


def set_simple(shape, text):
    if shape is None:
        return
    paras = shape.text_frame.paragraphs
    set_runs(paras[0], [(text, bool(paras[0].runs and paras[0].runs[0].font.bold))])
    for p in paras[1:]:
        shape.text_frame._txBody.remove(p._p)


def lead_split(s):
    """'Lead: rest' -> bold lead. Otherwise a short date or number at the start is bold."""
    m = re.match(r"^(.{3,45}?:)\s+(.*)$", s)
    if m:
        return [(m.group(1) + " ", True), (m.group(2), False)]
    m = re.match(r"^([\d.,–-]+(?: [A-Za-z]{3})?\b:?)\s+(.*)$", s)
    if m:
        return [(m.group(1) + " ", True), (m.group(2), False)]
    return [(s, False)]


def set_bullets(shape, bullets, keep_head=1, marker="• "):
    """Keep the first keep_head paragraphs (headings); replace the rest with bullets, cloning the format of
    the first bullet paragraph."""
    if shape is None:
        return
    tb = shape.text_frame._txBody
    paras = list(shape.text_frame.paragraphs)
    proto = paras[keep_head] if len(paras) > keep_head else paras[-1]
    proto_xml = copy.deepcopy(proto._p)
    for p in paras[keep_head:]:
        tb.remove(p._p)
    from pptx.text.text import _Paragraph
    for b in bullets:
        el = copy.deepcopy(proto_xml)
        tb.append(el)
        para = _Paragraph(el, shape.text_frame)
        parts = lead_split(b)
        parts[0] = (marker + parts[0][0], parts[0][1]) if parts[0][1] else (marker, True)
        if parts[0] == (marker, True):
            parts.append((b, False))
        set_runs(para, parts)


def set_fill(shape, rgb):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(rgb)


def fit_table(tbl, n_rows):
    """Make the table have n_rows rows (header included), cloning the last body row or removing rows."""
    rows = tbl._tbl.tr_lst
    while len(rows) < n_rows:
        tbl._tbl.append(copy.deepcopy(rows[-1] if len(rows) > 1 else rows[0]))
        rows = tbl._tbl.tr_lst
    while len(rows) > n_rows:
        tbl._tbl.remove(rows[-1])
        rows = tbl._tbl.tr_lst


def set_cell(cell, text):
    tf = cell.text_frame
    p = tf.paragraphs[0]
    if p.runs:
        set_runs(p, [(str(text), bool(p.runs[0].font.bold))])
    else:
        p.text = str(text)
    for extra in tf.paragraphs[1:]:
        tf._txBody.remove(extra._p)


def fill_table(tbl, rows, total_last=False):
    """rows exclude the header. If total_last, the existing last row (e.g. Total) formatting is kept for it."""
    body_proto = copy.deepcopy(tbl._tbl.tr_lst[1]) if len(tbl._tbl.tr_lst) > 1 else None
    last_proto = copy.deepcopy(tbl._tbl.tr_lst[-1]) if total_last else None
    for tr in tbl._tbl.tr_lst[1:]:
        tbl._tbl.remove(tr)
    for i, r in enumerate(rows):
        proto = last_proto if (total_last and i == len(rows) - 1) else body_proto
        tbl._tbl.append(copy.deepcopy(proto))
    from pptx.table import _Row
    for i, r in enumerate(rows, 1):
        row = tbl.rows[i]
        for j, v in enumerate(r[:len(row.cells)]):
            set_cell(row.cells[j], v)


def tables(slide):
    return [sh.table for sh in slide.shapes if sh.has_table]


def charts(slide):
    return [sh.chart for sh in slide.shapes if sh.has_chart]


def src_line(slide, text):
    sh = by_text(slide, r"^Source:")
    if sh is not None:
        set_simple(sh, text)


def subtitle(slide, text):
    """The takeaway line under the title = the first non-placeholder text box that is not the source line."""
    for sh in text_shapes(slide):
        t = sh.text_frame.text
        if not t.startswith("Source:"):
            set_simple(sh, text)
            return


def trunc(s, n):
    s = re.sub(r"\s+", " ", s or "").strip()
    if len(s) <= n:
        return s
    cut = s[:n].rsplit(" ", 1)[0].rstrip(" ,;·–-")
    return cut + "…"


def last_note(prog):
    parts = [p.strip() for p in re.split(r" · ", prog or "") if p.strip()]
    if not parts:
        return ""
    s = re.sub(r"^\d{1,2} [A-Z][a-z]{2}: ", "", parts[-1])
    return s


# ------------------------------------------------------------------ tracker figures
def read_tracker(path):
    j = json.load(open(path, encoding="utf-8"))
    if isinstance(j, list) and j and isinstance(j[0], dict) and "text" in j[0]:
        j = json.loads(j[0]["text"])
    j = j.get("content", j)
    vals = j.get("values", [])
    if "sheets" in j:  # get_spreadsheet with grid data (formattedValue) – take the Tracker tab
        for sh in j["sheets"]:
            if sh.get("properties", {}).get("title") == "Tracker":
                vals = [[c.get("formattedValue", "") for c in (rd.get("values") or [])]
                        for d in sh.get("data", []) for rd in (d.get("rowData") or [])]
    sec, out = None, {}
    for row in vals:
        if not row:
            continue
        m = re.match(r"^(\d)\. ", row[0] or "")
        if m:
            sec = int(m.group(1)); out[sec] = {}
            continue
        if sec and row[0] and row[0] not in ("", "Requests", "Flag") and len(row) >= 7:
            out[sec][row[0]] = row
    return out


def tracker_items(T):
    req, dlv, av, gap = T.get(4, {}), T.get(5, {}), T.get(6, {}), T.get(2, {})
    rows = []
    for item, (label, unit) in ITEM_LABEL.items():
        r, d, a, g = req.get(item), dlv.get(item), av.get(item), gap.get(item)
        if not r:
            continue
        per = [num(x) for x in r[2:6]]
        rall, dall, aall, gall = num(r[6]), num(d[6]) if d else 0, num(a[6]) if a else 0, num(g[6]) if g else 0
        if not any([rall, dall, aall]):
            continue
        rows.append(dict(item=item, label=label, unit=unit, per=per, req=rall, dlv=dall, av=aall, gap=gall))
    return rows


# ------------------------------------------------------------------ slides
def do_title(prs, D, date_long):
    s = prs.slides[0]
    TOUCHED.add(id(s))
    for sh in s.shapes:
        if sh.has_text_frame and re.search(r"Progress against IAP", sh.text_frame.text):
            set_simple(sh, f"Progress against IAP No. {D['cmd']['iap']['no']} · {date_long}")
            REPORT["refreshed"].append("title")
            return
    REPORT["not_found"].append("title subtitle")


def do_highlights(prs, D, T, notes, asof):
    s = find(prs, r"Highlights")
    if not s:
        return
    C, tx, ti = D["cmd"], D["cmd"]["text"], D["cmd"]["tiles"]
    b = tx["base"]
    day = (datetime.date.fromisoformat(C["today"]) - datetime.date.fromisoformat(tx["sod"]["start"])).days + 1
    tot = (datetime.date.fromisoformat(tx["sod"]["end"]) - datetime.date.fromisoformat(tx["sod"]["start"])).days + 1
    shp = text_shapes(s)
    line = notes.get("Highlights") or (f"Day {day} of {tot} of the State of National Disaster · {ti['open']:,} open requests · "
                                       f"{ti['overdue']} IAP {C['iap']['no']} actions past due · IAP {C['iap']['no'] + 1} due {C['iap']['next']}")
    set_simple(shp[0], trunc(line, 190))
    src_line(s, f"Source: COP {asof} – {b['src']} (baseline); WAF Water Cart Master Sheet (to {ti['waf_to']}); "
                f"NDMO maritime carting layer ({ti['sea_to']}); Requests, Resources and Offers Tracker ({asof}); "
                f"IAP {C['iap']['no']} action tracker ({asof}); DivEOC and NEOC reports.")
    big = {"pct": f"{b['pct']}%", "water": ml(ti['waf'] + ti['sea']), "open": f"{ti['open']:,}", "over": str(ti['overdue'])}
    small = {
        "pct": f"of {b['tot']:,} monitored rural communities Critical or source failed – " + (f"{b['ppl']:,} people; " if b.get('ppl') is not None else "") + f"{b['nowater']} with no water",
        "water": f"water delivered since 30 Oct – {ml(ti['waf'])} by WAF trucks (to {ti['waf_to']}), {ml(ti['sea'])} by sea",
        "open": f"open requests ({ti['logged']:,} logged; {ti['delivered']} delivered) – {ti['noqty']} still need a quantity",
        "over": f"IAP {C['iap']['no']} actions past due · {ti['done']} of {ti['acts']} reported done",
    }
    keys = {"pct": r"%$", "water": r" ML$", "open": None, "over": None}
    # tile pairs in order: big number box followed by its caption box
    pairs, i = [], 0
    while i < len(shp) - 1:
        t = shp[i].text_frame.text.strip()
        if re.fullmatch(r"[\d.,]+%?|[\d.,]+ ML", t):
            pairs.append((shp[i], shp[i + 1])); i += 2
        else:
            i += 1
    for (bx, cap), k in zip(pairs, ["pct", "water", "open", "over"]):
        set_simple(bx, big[k]); set_simple(cap, small[k])
    if len(pairs) != 4:
        REPORT["warnings"].append(f"Highlights: found {len(pairs)} figure tiles, expected 4")
    set_bullets(by_text(s, r"^Where we are"), tx["where"])
    dec = [d for d in C["dec"] if d["status"] in ("Proposed", "Agreed")]
    box = by_text(s, r"^Decisions needed")
    if box is not None:
        tb = box.text_frame._txBody
        paras = list(box.text_frame.paragraphs)
        proto = copy.deepcopy(paras[1]._p)
        for p in paras[1:]:
            tb.remove(p._p)
        from pptx.text.text import _Paragraph
        for n, d in enumerate(dec[:5], 1):
            el = copy.deepcopy(proto); tb.append(el)
            set_runs(_Paragraph(el, box.text_frame), [(f"{n}  ", True), (trunc(dec_text(d), 120), False)])
    REPORT["refreshed"].append("Highlights")


def dec_text(d):
    t = re.sub(r"\s*\((NDRMO proposal|to confirm)\)\.?$", "", d["text"]).strip()
    return re.sub(r"^Decide: ", "", t)


def open_by_type(D):
    cnt = {d: [0, 0, 0, 0] for d in DIVS}
    for r in D["req"] + D.get("creq", []):  # carting requests sit in their own sheet since 10 Dec 2026
        if r.get("rstat") != "Open" or r["div"] not in cnt:
            continue
        it = r.get("item", "")
        k = 0 if it.startswith("Tank") else 1 if it == "Water carting (L)" else 2 if it.startswith("Bottled") else 3
        cnt[r["div"]][k] += 1
    return cnt


CART_OPEN = {}  # litres asked on open carting requests by division (Water Carting Requests sheet), set in do_open_requests


def main_items(T, div_i):
    req = T.get(4, {})
    parts = []
    t5, t10 = num(req.get("Tank 5,000 L", [0] * 7)[2 + div_i]), num(req.get("Tank 10,000 L", [0] * 7)[2 + div_i])
    if t5 + t10:
        parts.append(f"{t5 + t10:,.0f} tanks")
    c = CART_OPEN.get(DIVS[div_i], 0) or num(req.get("Water carting (L)", [0] * 7)[2 + div_i])
    if c:
        parts.append(f"carting {c / 1e6:,.2f} ML stated")
    bw = num(req.get("Bottled water (cartons)", [0] * 7)[2 + div_i])
    if bw:
        parts.append(f"{bw:,.0f} cartons")
    bh = num(req.get("Borehole / pump", [0] * 7)[2 + div_i])
    if bh:
        parts.append(f"{bh:,.0f} boreholes/pumps")
    v = num(req.get("Vehicle", [0] * 7)[2 + div_i])
    if v:
        parts.append(f"{v:,.0f} vehicles")
    return "; ".join(parts) or "–"


def do_open_requests(prs, D, T, notes, asof):
    s = find(prs, r"Open requests$")
    if not s:
        return
    ti = D["cmd"]["tiles"]
    for r in D.get("creq", []):
        if r.get("rstat") in ("Open", "In progress") and isinstance(r.get("qn"), (int, float)):
            CART_OPEN[r["div"]] = CART_OPEN.get(r["div"], 0) + r["qn"]
    g = T.get(1, {})
    row = lambda k: [num(x) for x in (g.get(k) or [0] * 7)[2:7]]
    logged, opn, dl, noq = row("Requests (total)"), row("Open (status Open)"), row("Delivered (in full, or reported)"), row("Open requests with qty to confirm")
    shp = text_shapes(s)
    cr = D.get("creq", [])
    ctxt = (f" · water carting (own sheet): {len(cr):,} requests, {sum(r.get('rstat') == 'Open' for r in cr):,} open" if cr else "")
    set_simple(shp[0], f"{logged[4]:,.0f} requests logged · {opn[4]:,.0f} open · {dl[4]:,.0f} delivered · {noq[4]:,.0f} open requests still have no quantity{ctxt}")
    src_line(s, f"Source: Requests, Resources and Offers Tracker – {asof} (NEOC IM folder): division sheets and Tracker tab. Quantities as reported; open = status Open.")
    rows = [[d, fmt(logged[i]), fmt(opn[i]), fmt(dl[i]), main_items(T, i)] for i, d in enumerate(DIVS)]
    rows.append(["Total", fmt(logged[4]), fmt(opn[4]), fmt(dl[4]), f"{noq[4]:,.0f} open requests still need a quantity from the DivEOC"])
    tb = tables(s)
    if tb:
        fill_table(tb[0], rows, total_last=True)
    cnt = open_by_type(D)
    ch = charts(s)
    if ch:
        cd = CategoryChartData(); cd.categories = DIVS
        for k, name in enumerate(["Water tanks", "Water carting and supply by sea", "Bottled water", "Other (piping, pumps, fuel, trucks, funding)"]):
            cd.add_series(name, [cnt[d][k] for d in DIVS])
        ch[0].replace_data(cd)
    cap = by_text(s, r"^Open requests by division and type")
    if cap is not None:
        set_simple(cap, f"Open requests by division and type ({sum(sum(v) for v in cnt.values()):,})")
    items = {r["item"]: r for r in tracker_items(T)}
    tanks = sum(items[k]["req"] - items[k]["av"] if k in items else 0 for k in ("Tank 5,000 L", "Tank 10,000 L"))
    tanks_req = sum(items[k]["req"] if k in items else 0 for k in ("Tank 5,000 L", "Tank 10,000 L"))
    bw_gap = items.get("Bottled water (cartons)", {}).get("gap", 0)
    figs = [(fmt(opn[4]), "open requests"), (fmt(tanks_req), "large tanks on open requests"), (fmt(bw_gap), "cartons still needed after stock")]
    pairs, i = [], 0
    while i < len(shp) - 1:
        if re.fullmatch(r"[\d.,()–]+", shp[i].text_frame.text.strip()):
            pairs.append((shp[i], shp[i + 1])); i += 2
        else:
            i += 1
    for (bx, cap2), (v, c) in zip(pairs, figs):
        set_simple(bx, v); set_simple(cap2, c)
    ask = by_text(s, r"^Ask of command")
    if ask is not None and notes.get("Open requests ask"):
        set_bullets(ask, notes["Open requests ask"])
    elif ask is not None:
        set_bullets(ask, [f"Tanks: decide procurement for the {tanks_req:,.0f} large tanks on open requests (none in stock); fund the bottled-water balance ({fmt(bw_gap)} cartons)",
                          f"DivEOCs: close delivered items and add quantities to the {noq[4]:,.0f} open requests that have none"])
    REPORT["refreshed"].append("Open requests")


def item_table_rows(T, with_div=True):
    rows = []
    for r in tracker_items(T):
        if with_div:
            rows.append([r["label"], r["unit"]] + [fmt(x) for x in r["per"]] + [fmt(r["req"]), fmt(r["dlv"]), fmt(r["av"]), fmt(r["gap"])])
    return rows


def do_by_item(prs, D, T, notes, asof):
    s = find(prs, r"Open requests · by item")
    if not s:
        return
    items = {r["item"]: r for r in tracker_items(T)}
    tanks = sum(items[k]["req"] for k in ("Tank 5,000 L", "Tank 10,000 L") if k in items)
    bw = items.get("Bottled water (cartons)", {}).get("gap", 0)
    subtitle(s, notes.get("Open requests · by item") or f"Large tanks and bottled water are the open gaps – {tanks:,.0f} tanks on open requests with none in stock; {fmt(bw)} cartons still needed after stock on hand")
    src_line(s, f"Source: Requests, Resources and Offers Tracker – {asof} (NEOC IM folder): division sheets and Tracker tab. Quantities as reported; open = status Open.")
    tb = tables(s)
    if tb:
        fill_table(tb[0], item_table_rows(T))
        color_gap(tb[0], 9)
    noq = num((T.get(1, {}).get("Open requests with qty to confirm") or [0] * 7)[6])
    foot = by_text(s, r"^Requested = ")
    if foot is not None:
        set_simple(foot, f"Requested = quantities on open requests ({noq:,.0f} open requests give no number and are not counted). Delivered includes water already carted. Gap = requested − available; brackets = more available than requested. Vehicles available are the carting fleets already at work.")
    REPORT["refreshed"].append("Open requests · by item and division")


def do_objectives(prs, D, notes, asof):
    C = D["cmd"]
    s = find(prs, r"IAP \d+: mission and objective status")
    if not s:
        return
    t = s.shapes.title if s.shapes.title is not None else None
    if t is not None:
        set_simple(t, f"IAP {C['iap']['no']}: mission and objective status")
    shp = text_shapes(s)
    set_simple(shp[0], f"Mission: {C['text']['mission']}")
    src_line(s, f"Source: NEOC IAP No. {C['iap']['no']} ({C['iap']['issued']}), Annex 1; IAP {C['iap']['no']} action tracker ({asof}); ratings are NDRMO assessments worked out from the action tracker (a manual rating in the IM sheet wins).")
    objs = {o["no"]: o for o in C["objs"]}
    nums = [sh for sh in shp if re.fullmatch(r"\d", sh.text_frame.text.strip())]
    is_pill = lambda sh: re.sub(r" \(manual\)$", "", sh.text_frame.text.strip()) in RATING_RGB
    pills = [sh for sh in s.shapes if sh.has_text_frame and not sh.is_placeholder and is_pill(sh)]
    shp = [sh for sh in shp if not is_pill(sh)]
    for nb in nums:
        n = int(nb.text_frame.text.strip())
        o = objs.get(n)
        if not o:
            continue
        idx = shp.index(nb)
        head, summ = shp[idx + 1], shp[idx + 2] if idx + 2 < len(shp) else None
        paras = head.text_frame.paragraphs
        set_runs(paras[0], [(o["name"], True)])
        extra = f"{o['n']} action{'s' if o['n'] != 1 else ''}" + (f" · {o['overdue']} past due" if o.get("overdue") else "") + (f" · {o['pend']} pending decision" if o.get("pend") else "")
        if len(paras) > 1:
            set_runs(paras[1], [(extra, False)])
        line = (notes.get("obj") or {}).get(str(n)) or o.get("basis") or ""
        if summ is not None and not summ.text_frame.text.strip() in RATING_RGB:
            set_simple(summ, trunc(line, 170))
    # pills in visual order match objective order
    pills.sort(key=lambda sh: (sh.top, sh.left))
    for sh, o in zip(pills, sorted(C["objs"], key=lambda o: o["no"])):
        r = o["rating"]
        set_simple(sh, r + (" (manual)" if o.get("manual") else ""))
        set_fill(sh, RATING_RGB.get(r, "5A6778"))
    REPORT["refreshed"].append("objectives")


def do_obj1_national(prs, D, notes, asof):
    s = find(prs, r"Objective 1 · Safe water: national")
    if not s:
        return
    C, ti = D["cmd"], D["cmd"]["tiles"]
    cart = D["cart"]["sum"]
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 1 national") or f"{ml(ti['waf'] + ti['sea'])} delivered since 30 Oct – {ml(ti['waf'])} by WAF trucks (to {ti['waf_to']}), {ml(ti['sea'])} by sea")
    sc = notes.get("station_chart")
    ch = charts(s)
    if sc and ch:
        cd = CategoryChartData(); cd.categories = sc["cats"]
        cd.add_series("Facilitated", sc["facilitated"]); cd.add_series("Pending", sc["pending"])
        ch[0].replace_data(cd)
        cap = by_text(s, r"^WAF West carting requests")
        if cap is not None:
            set_simple(cap, f"WAF West carting requests by station, {sc['date']} ({sum(sc['facilitated']) + sum(sc['pending']):,})")
    elif ch:
        REPORT["warnings"].append("Objective 1 national: station chart left as in the base deck (no station figures given)")
    src_line(s, f"Source: WAF Water Cart Master Sheet (to {ti['waf_to']}, Daily Log); NDMO maritime carting layer ({ti['sea_to']}); DivEOC reports; COP {asof}. Station chart: as in the previous deck (WAF West carting report) – check its date.")
    by = cart.get("byreg", {})
    for i, sh in enumerate(shp):
        t = sh.text_frame.text.strip()
        if re.fullmatch(r"[\d.,]+ ML", t) and i + 1 < len(shp):
            cap = shp[i + 1]
            if "WAF" in cap.text_frame.text:
                set_simple(sh, ml(ti["waf"]))
                set_simple(cap, f"carted by WAF trucks, {cart.get('first', '30 Oct')} – {ti['waf_to']} (" + " · ".join(f"{k[0]} {v / 1e6:,.2f}" for k, v in by.items()) + ")")
            elif "sea" in cap.text_frame.text:
                set_simple(sh, ml(ti["sea"]))
                set_simple(cap, f"by sea (NDMO layer, {ti['sea_to']}) – {ml(ti['waf'] + ti['sea'])} in all")
    set_bullets(by_text(s, r"^Sea and fill points"), C["text"]["sea"])
    set_bullets(by_text(s, r"^Pressure points"), C["text"]["press"])
    REPORT["refreshed"].append("Objective 1 national (chart left as it is)")


def do_obj1_divs(prs, D, notes, asof):
    s = find(prs, r"Objective 1 · Safe water: by division")
    if not s:
        return
    dv = D["cmd"]["text"]["divs"]
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 1 divisions") or "Status as the DivEOCs report it: " + " · ".join(f"{d} {dv[d].get('rag', '')}" for d in DIVS if d in dv))
    src_line(s, "Source: " + "; ".join(dv[d]["src"] for d in DIVS if dv.get(d)) + ".")
    for d in DIVS:
        nm = next((sh for sh in shp if sh.text_frame.text.strip() == d), None)
        if nm is None or d not in dv:
            REPORT["warnings"].append(f"division card {d} not found"); continue
        # pill = autoshape whose text is a RAG word and is nearest below/right of the name
        pill = min((sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip() in RAG_RGB),
                   key=lambda sh: abs(sh.top - nm.top) + abs(sh.left - nm.left))
        rag = dv[d].get("rag") or pill.text_frame.text.strip()
        set_simple(pill, rag); set_fill(pill, RAG_RGB.get(rag, "5A6778"))
        body = min((sh for sh in shp if sh.text_frame.text.startswith("•")), key=lambda sh: abs(sh.top - nm.top) + abs(sh.left - nm.left))
        set_bullets(body, dv[d]["b"], keep_head=0)
    REPORT["refreshed"].append("Objective 1 by division")


def act_rows(D, obj, notes, cols):
    rows = []
    lat = notes.get("latest") or {}
    for a in D["cmd"]["acts"]:
        if a["obj"] != obj:
            continue
        due = short_date(a["due"]) if a.get("due") else (a.get("duew") or "TBC")
        latest = lat.get(a["ref"]) or trunc(a.get("gap") or last_note(a.get("prog")), 70)
        full = {"ref": a["ref"], "short": a["short"], "lead": trunc(a.get("lead", ""), 32), "due": due, "status": a["status"], "latest": latest}
        rows.append([full[c] for c in cols])
    return rows


STATUS_RGB = {"Done": "2E7D4F", "In progress": "C97A10", "Pending decision": "C0392B", "Not started": "7F8C8D"}


def color_status(tbl, col):
    for r in list(tbl.rows)[1:]:
        c = r.cells[col]
        rgb = STATUS_RGB.get(c.text.strip())
        if rgb:
            c.fill.solid(); c.fill.fore_color.rgb = RGBColor.from_string(rgb)


def color_gap(tbl, col):
    for r in list(tbl.rows)[1:]:
        c = r.cells[col]
        v = c.text.strip()
        if v in ("", "–"):
            continue
        c.fill.solid(); c.fill.fore_color.rgb = RGBColor.from_string("2E7D4F" if v.startswith("(") else "C0392B")


def do_obj1_actions(prs, D, notes, asof):
    C = D["cmd"]
    s = find(prs, r"Objective 1 · IAP \d+ actions")
    if not s:
        return
    if s.shapes.title is not None:
        set_simple(s.shapes.title, f"Objective 1 · IAP {C['iap']['no']} actions")
    o = next(o for o in C["objs"] if o["no"] == 1)
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 1 actions") or f"{o['overdue']} actions past due and {o['pend']} waiting on a decision; {o['done']} of {o['n']} reported complete")
    src_line(s, f"Source: IAP {C['iap']['no']} Annex 1 ({C['iap']['issued']}); IAP {C['iap']['no']} action tracker ({asof}, NEOC IM folder › 08 IAP Tracker). Status and \"latest\" are NDRMO's reading of the reports – to confirm with the lead.")
    tb = tables(s)
    if tb:
        fill_table(tb[0], act_rows(D, 1, notes, ["ref", "short", "lead", "due", "status", "latest"]))
        color_status(tb[0], 4)
    REPORT["refreshed"].append("Objective 1 actions")


def do_gaps(prs, D, T, notes, asof):
    s = find(prs, r"Objective 1 · Safe water: gaps")
    if not s:
        return
    items = {r["item"]: r for r in tracker_items(T)}
    tanks = sum(items[k]["req"] for k in ("Tank 5,000 L", "Tank 10,000 L") if k in items)
    bw = items.get("Bottled water (cartons)", {}).get("gap", 0)
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 1 gaps") or f"{tanks:,.0f} large tanks on open requests with none in stock; bottled water needs the balance of {fmt(bw)} cartons")
    src_line(s, f"Source: Requests, Resources and Offers Tracker – {asof} (NEOC IM folder): division sheets and Tracker tab. Quantities as reported; open = status Open.")
    figs = [(fmt(tanks), "large tanks on open requests (5,000–10,000 L) – none in stock"), (fmt(bw), "cartons of bottled water still needed after stock")]
    pairs, i = [], 0
    while i < len(shp) - 1:
        if re.fullmatch(r"[\d.,()–]+", shp[i].text_frame.text.strip()):
            pairs.append((shp[i], shp[i + 1])); i += 2
        else:
            i += 1
    for (bx, cap), (v, c) in zip(pairs, figs):
        set_simple(bx, v); set_simple(cap, c)
    order = ["Tank 5,000 L", "Tank 10,000 L", "Bottled water (cartons)", "Water carting (L)", "Fuel (L)", "Borehole / pump", "Collapsible container"]
    lab = {"Tank 5,000 L": "Water tanks 5,000 L", "Tank 10,000 L": "Water tanks 10,000 L", "Bottled water (cartons)": "Bottled water (cartons)",
           "Water carting (L)": "Water carting (litres)", "Fuel (L)": "Fuel (litres)", "Borehole / pump": "Boreholes and pumps", "Collapsible container": "Collapsible containers"}
    old = {}
    tb = tables(s)
    if tb:
        for r in list(tb[0].rows)[1:]:
            old[r.cells[0].text] = r.cells[len(r.cells) - 1].text
        rows = []
        for k in order:
            r = items.get(k)
            if not r:
                continue
            rows.append([lab[k], fmt(r["req"]), fmt(r["av"]), fmt(r["dlv"]), fmt(r["gap"]), (notes.get("gap notes") or {}).get(k, "No stock listed" if r["req"] and not r["av"] else "")])
        fill_table(tb[0], rows)
        color_gap(tb[0], 4)
    noq = num((T.get(1, {}).get("Open requests with qty to confirm") or [0] * 7)[6])
    set_bullets(by_text(s, r"^Ask of command"), notes.get("Objective 1 gaps ask") or [
        f"Tanks: decide procurement for the {tanks:,.0f} large tanks on open requests – Priority 1 sites, health facilities and schools first",
        f"Bottled water: fund or source the balance of {fmt(bw)} cartons",
        f"DivEOCs: add quantities to the {noq:,.0f} open requests that have none"], keep_head=2)
    REPORT["refreshed"].append("Objective 1 gaps")


def do_obj3(prs, D, notes, asof):
    s = find(prs, r"Objective 3 · ")
    if not s:
        return
    o3 = D["cmd"]["text"]["obj3"]
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 3") or trunc(o3["health"][0], 160))
    src_line(s, f"Source: COP command brief ({asof}) from NEOC Situation Updates, DivEOC reports, MoE and MoHMS sections and Fiji Met.")
    set_bullets(by_text(s, r"^Health and WASH"), o3["health"])
    set_bullets(by_text(s, r"^Schools"), o3["schools"])
    set_bullets(by_text(s, r"^Concurrent hazards"), o3["haz"])
    REPORT["refreshed"].append("Objective 3")


def do_obj45(prs, D, notes, asof):
    s = find(prs, r"Objectives 4 and 5")
    if not s:
        return
    o = D["cmd"]["text"]["obj45"]
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objectives 4 and 5") or trunc(o["partners"][0], 160))
    src_line(s, f"Source: COP command brief ({asof}) from DFAT–NDRMO correspondence, the Aid Coordination Register, NEOC Situation Updates and media releases; Australia table as in the base deck.")
    set_bullets(by_text(s, r"^Other partners"), o["partners"])
    set_bullets(by_text(s, r"^Public information"), o["pi"], keep_head=2)
    REPORT["refreshed"].append("Objectives 4 and 5 (Australia table left as it is)")


def do_obj6(prs, D, notes, asof):
    s = find(prs, r"Objective 6 · ")
    if not s:
        return
    C = D["cmd"]; o6 = C["text"]["obj6"]
    shp = text_shapes(s)
    set_simple(shp[0], notes.get("Objective 6") or trunc(o6["blockers"][0], 160))
    src_line(s, f"Source: NEOC IAP No. {C['iap']['no']}, Section 4 and Annex 2 (budget); IAP {C['iap']['no']} action tracker ({asof}); DivEOC reports.")
    tb = tables(s)
    if len(tb) >= 1:
        rows = [[b[0], fmt(b[1]) if b[1] is not None else "TBC", b[2]] for b in o6["budget"]]
        rows.append(["Total – one month", fmt(o6.get("total")), o6.get("note", "")])
        fill_table(tb[0], rows, total_last=True)
    if len(tb) >= 2:
        fill_table(tb[1], act_rows(D, 6, notes, ["ref", "short", "status", "latest"]))
        color_status(tb[1], 2)
    set_bullets(by_text(s, r"^Blockers"), o6["blockers"])
    REPORT["refreshed"].append("Objective 6")


def do_decisions(prs, D, notes, asof):
    C = D["cmd"]
    s = find(prs, r"Decisions and the next")
    if not s:
        return
    shp = text_shapes(s)
    set_simple(shp[0], f"Grouped by IAP {C['iap']['no']} objective · NDRMO proposals for command · IAP {C['iap']['no'] + 1} due {C['iap']['next']}")
    src_line(s, f"Source: COP command brief ({asof}): IAP {C['iap']['no']} action tracker, proposed decisions and next steps from NEOC and DivEOC reports.")
    pills = sorted([sh for sh in s.shapes if sh.has_text_frame and re.fullmatch(r"Obj \d", sh.text_frame.text.strip())], key=lambda sh: sh.top)
    texts = []
    for p in pills:
        t = min((sh for sh in shp if abs(sh.top - p.top) < 200000 and sh.left > p.left and not re.fullmatch(r"Obj \d", sh.text_frame.text.strip())),
                key=lambda sh: sh.left - p.left, default=None)
        texts.append(t)
    dec = [d for d in C["dec"] if d["status"] in ("Agreed", "Proposed")]
    dec.sort(key=lambda d: (d["status"] != "Agreed", not d["text"].startswith("Decide"), not d["id"].startswith("P-"), d["obj"]))
    for i, (p, t) in enumerate(zip(pills, texts)):
        if i < len(dec):
            set_simple(p, f"Obj {dec[i]['obj']}")
            if t is not None:
                set_simple(t, trunc(dec_text(dec[i]), 95) + (" (agreed)" if dec[i]["status"] == "Agreed" else ""))
        else:
            set_simple(p, " ")
            if t is not None:
                set_simple(t, " ")
    if len(dec) > len(pills):
        REPORT["warnings"].append(f"{len(dec) - len(pills)} more proposed decisions than slots – see the COP")
    # next days: date boxes like "6 Dec" with the text box to their right
    dboxes = sorted([sh for sh in shp if re.fullmatch(r"\d{1,2} [A-Z][a-z]{2}", sh.text_frame.text.strip())], key=lambda sh: sh.top)
    today = C["today"]
    nxt = [n for n in C["text"]["next"] if n[0] >= today]
    for i, db in enumerate(dboxes):
        t = min((sh for sh in shp if abs(sh.top - db.top) < 200000 and sh.left > db.left), key=lambda sh: sh.left - db.left, default=None)
        if i < len(nxt):
            set_simple(db, short_date(nxt[i][0]))
            if t is not None:
                set_simple(t, trunc(nxt[i][1], 110))
        else:
            set_simple(db, " ")
            if t is not None:
                set_simple(t, " ")
    REPORT["refreshed"].append("Decisions and next days")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", required=True)
    ap.add_argument("--tracker", required=True)
    ap.add_argument("--notes")
    ap.add_argument("--date", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    D = read_D()
    T = read_tracker(a.tracker)
    notes = json.load(open(a.notes, encoding="utf-8")) if a.notes else {}
    asof = D["cmd"].get("asof", "")
    prs = Presentation(a.base)
    do_title(prs, D, a.date)
    do_highlights(prs, D, T, notes, asof)
    do_open_requests(prs, D, T, notes, asof)
    do_by_item(prs, D, T, notes, asof)
    do_objectives(prs, D, notes, asof)
    do_obj1_national(prs, D, notes, asof)
    do_obj1_divs(prs, D, notes, asof)
    do_obj1_actions(prs, D, notes, asof)
    do_gaps(prs, D, T, notes, asof)
    do_obj3(prs, D, notes, asof)
    do_obj45(prs, D, notes, asof)
    do_obj6(prs, D, notes, asof)
    do_decisions(prs, D, notes, asof)
    for s in prs.slides:
        if id(s) not in TOUCHED:
            REPORT["left"].append(title_of(s) or "(slide without a title)")
    prs.save(a.out)
    print(json.dumps(REPORT, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
