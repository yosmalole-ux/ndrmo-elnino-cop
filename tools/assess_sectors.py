#!/usr/bin/env python3
"""Joint Multisectoral Drought Assessment – findings by sector, for the COP sector tabs and map layers.

Reads a KoBo export (xlsx, "labels" version) and writes D.assess.sec:
  {asof, src, forms, ind: [{k, sec, grp, label, unit, bad}], div: {k: {division: [bad, answered]}},
   pts: {point id: {k: [bad, answered]}}, unmatched: n}
Each indicator is one question of the form; "bad" lists the answers that count as a problem.
Community questions (F1) count places (a place counts once – as a problem if any of its F1 forms says so);
household, school, health-facility and women's-group questions count forms.
Rows are matched to D.assess.pts by community code, then community name, then the nearest point
within 2 km in the same division (the same rule used for the assessment points).

  python3 tools/assess_sectors.py <kobo export.xlsx> --asof "7 Dec 2026, 0800 hrs" --title "<Drive file title>"

Agreed with Yos on 10 Dec 2026: joint assessment results shown on the sector tabs and map layers.
Field data, not validated – labelled as such on the COP.
"""
import argparse, collections, math, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from im_sync import read_D, write_D

NA = re.compile(r"^(don't know|no data|not applicable|prefer not|unknown|no livestock|no crops grown|no care was needed|"
                r"no child currently attending|no one needs regular medicine|no feeding programme|not observed|"
                r"household has no toilet access|no electricity supply)", re.I)
LOW = ["0 days – already empty / no safe water", "1–7 days", "8–14 days"]
YP = ["Yes", "Partly / varies across the community", "Partly"]

# (key, sector, group, label, form unit, question (start of the column header), answers that count as a problem)
IND = [
    ("w1", "WASH", "Water", "Water sources dried up or much lower", "places", "Have any water sources dried up or significantly decreased?", YP),
    ("w2", "WASH", "Water", "People not treating drinking water", "places", "Are people treating water before drinking?", ["No"]),
    ("w3", "WASH", "Water", "Contamination of water sources reported", "places", "Have there been reports of contamination in water sources?", YP),
    ("w9", "WASH", "Water", "Households with 14 days or less of safe drinking water", "households", "If no rain falls and no water is delivered, how long will the household's current safe dri", LOW),
    ("w10", "WASH", "Water", "Households that bought water (past 30 days)", "households", "Did the household buy water in the last 30 days?", ["Yes"]),
    ("w4", "WASH", "Hygiene", "Not enough hygiene supplies", "places", "Are sufficient hygiene supplies available in the community?", ["No", "Partly / varies across the community"]),
    ("w5", "WASH", "Hygiene", "Sanitation and handwashing affected", "places", "Has reduced water availability affected sanitation and handwashing", YP),
    ("w6", "WASH", "Hygiene", "Households without enough water for basic hygiene (past 7 days)", "households", "In the past 7 days, did your household have enough water for basic hygiene?", ["Sometimes not enough", "Never enough"]),
    ("w7", "WASH", "Hygiene", "Households without soap and water at the handwashing place", "households", "Are both soap and water available at your household's handwashing place now?", ["Water only", "No handwashing place", "Neither", "Soap only"]),
    ("w8", "WASH", "Hygiene", "Households that could not use their usual toilet (past 7 days)", "households", "In the past 7 days, did water shortage prevent your household from using its usual toilet?", ["Yes"]),
    ("h1", "HEALTH", "Illness", "Increase in water-related illness reported", "places", "Have there been any increases in water-related illnesses?", YP),
    ("h2", "HEALTH", "Illness", "Households with diarrhoea (past 2 weeks)", "households", "HE1. In the past 2 weeks, has anyone in the household had diarrhoea?", ["Yes"]),
    ("h3", "HEALTH", "Access to care", "Households unable to get health care because of water (past 7 days)", "households", "In the past 7 days, was anyone in the household unable to get health care", ["Yes"]),
    ("h4", "HEALTH", "Health facilities – water", "Health facilities with no water on the premises today", "health facilities", "Is water available from this source on the premises today?", ["No"]),
    ("h5", "HEALTH", "Health facilities – water", "Health facilities with 14 days or less of water", "health facilities", "HE7. If no rain falls and no water is delivered, how long will the facility's wa", LOW),
    ("h6", "HEALTH", "Health facilities – water", "Health facilities without soap and water at all points of care", "health facilities", "Are soap and water (or hand rub) available at points of care?", ["At none", "At some points of care"]),
    ("h7", "HEALTH", "Illness", "Health facilities reporting changes in disease patterns (community view)", "places", "Are health facilities reporting changes in disease patterns?", YP),
    ("h8", "HEALTH", "Illness", "Facilities seeing more diarrhoea or gastroenteritis than last year", "health facilities", "…Diarrhoea / gastroenteritis", ["Higher", "Much higher"]),
    ("h9", "HEALTH", "Illness", "Facilities seeing more dehydration than last year", "health facilities", "…Dehydration", ["Higher", "Much higher"]),
    ("h10", "HEALTH", "Illness", "Facilities seeing more skin infections than last year", "health facilities", "…Skin infections", ["Higher", "Much higher"]),
    ("h11", "HEALTH", "Access to care", "Households where someone could not get regular medicine (past 30 days)", "households", "HE4. Has anyone who needs regular medicine been unable to get it", ["Yes"]),
    ("h12", "HEALTH", "Health facilities – services", "Facilities that reduced or stopped services because of water", "health facilities", "HE7. Which services have been reduced or stopped because of water shortage?/None reduced", "NUM==0"),
    ("h13", "HEALTH", "Health facilities – services", "Facilities with no backup power", "health facilities", "HE8. Does the facility have backup power?", ["No"]),
    ("h14", "HEALTH", "Health facilities – services", "Facilities where the cold chain is not working", "health facilities", "HE8. Is the cold chain working?", ["No"]),
    ("h15", "HEALTH", "Health facilities – supplies", "Facilities out of oral rehydration salts", "health facilities", "HE9. Which of these are out of stock?/Oral rehydration salts", "NUM>0"),
    ("h16", "HEALTH", "Health facilities – supplies", "Facilities out of water purification tablets", "health facilities", "HE9. Which of these are out of stock?/Water purification tablets", "NUM>0"),
    ("h17", "HEALTH", "Health facilities – supplies", "Facilities out of zinc", "health facilities", "HE9. Which of these are out of stock?/Zinc", "NUM>0"),
    ("e1", "EDU", "Schools", "Schools short of water (community view)", "places", "Are schools experiencing water shortages?", YP),
    ("e2", "EDU", "Schools", "Student attendance affected (community view)", "places", "Has student attendance been affected?", YP),
    ("e3", "EDU", "Children", "Children missing school to collect water (community view)", "places", "Are children missing school due to water collection responsibilities?", YP),
    ("e4", "EDU", "Children", "Households where a child missed school (past 7 days)", "households", "In the past 7 days, did any child in your household miss school", ["Yes"]),
    ("e5", "EDU", "Schools", "Schools without a reliable water supply", "schools", "Is the school currently receiving a reliable water supply?", ["Sometimes available", "Unavailable"]),
    ("e6", "EDU", "Schools", "Schools with 14 days or less of stored water", "schools", "Without an external water supply, how long can the school's stored water meet", LOW),
    ("e7", "EDU", "Schools", "Schools that lost school days to water (past 30 days)", "schools", "ED1. School days lost to closure or shortened hours", "NUM>0"),
    ("e8", "EDU", "Schools", "Schools no longer practising handwashing", "schools", "Is the school still practising handwashing?", ["No"]),
    ("f1", "FSL", "Crops", "Crop failure or widespread wilting", "places", "AG1. What is the condition of food gardens and crops now?", ["Crop failure", "Widespread wilting or low yields"]),
    ("f2", "FSL", "Crops", "More than half of farming households lost crops", "places", "AG3. About what share of farming households have lost crops", ["51–75%", "Over 75%"]),
    ("f3", "FSL", "Crops", "Seeds and planting material not available", "places", "AG10. Are seeds and planting material available", ["No"]),
    ("f4", "FSL", "Livestock", "Pasture bare or dry", "places", "AG5. Condition of pasture and grazing land", ["Bare or dry"]),
    ("f5", "FSL", "Livestock", "Livestock losing weight, sick or dying", "places", "AG6. Condition of livestock", ["Losing weight", "Sick", "Deaths reported"]),
    ("f6", "FSL", "Livestock", "Not enough water for livestock", "places", "AG8. Is there enough water for livestock?", ["Not enough", "Sometimes not enough"]),
    ("f7", "FSL", "Food", "Food prices much higher than normal", "places", "FS7. Are food prices higher than normal", ["Much higher", "Items not available"]),
    ("f8", "FSL", "Food", "Households with food stocks for under 1 week", "households", "FS2. How long will the household's food stocks last?", ["Under 1 week", "None"]),
    ("f9", "FSL", "Income", "Households whose income fell a lot or was lost", "households", "FS5. Has household income fallen because of the dry conditions?", ["A lot", "Lost completely"]),
    ("f10", "FSL", "Hazards", "Bush or grass fires in the last 30 days", "places", "AG11. Have there been bush or grass fires in or near the community", ["Yes"]),
    ("p1", "SP", "Water collection", "Protection concerns from longer walks for water", "places", "Have any protection concerns emerged due to longer distances", YP),
    ("p2", "SP", "Water collection", "Households where people feel unsafe collecting water", "households", "Do women, girls or other people feel unsafe when collecting water", ["Yes"]),
    ("p3", "SP", "Water collection", "Water points not safe or accessible for women, older people or people with disabilities", "women's groups", "PR6. Are water points and distribution points safe and accessible", ["No", "Partly"]),
    ("p4", "SP", "Community", "Conflicts or tensions over water", "places", "Are there conflicts or tensions over water access?", YP),
    ("p5", "SP", "Community", "People moved away because of the drought", "places", "Have any households or individuals left this community", ["Yes"]),
    ("p6", "SP", "Women and children", "More stress or tension in households (women's groups)", "women's groups", "PR3. Since the dry period began, have women noticed more stress", ["Some increase", "Large increase"]),
    ("p7", "SP", "Women and children", "Children left alone, kept out of school or sent to work", "women's groups", "PR4. Are children being left alone, kept out of school", ["Yes"]),
    ("p8", "SP", "Women and children", "Women and girls who do not all know where to get help", "women's groups", "PR5. Do women and girls know where to get help", ["No", "Some"]),
    ("p9", "SP", "Women and children", "Not enough water for menstrual hygiene (households)", "households", "Enough water for menstrual hygiene needs of women and girls?", ["Sometimes not enough", "Never enough"]),
    ("p10", "SP", "Care", "Care institutions with 14 days or less of water", "places", "PR2. How long will the care institution's safe water last?", LOW),
    ("i1", "WAF", "Power", "Power cuts in the last 7 days", "places", "EN2. Power cuts in the last 7 days", ["1–2", "3 or more", "Daily"]),
    ("i2", "WAF", "Power", "Water pumps depend on grid power or fuel", "places", "EN3. Do the community's water pumps depend on grid power or fuel?", ["Yes"]),
    ("i3", "WAF", "Access", "Water truck cannot reach the community storage point", "places", "LG2. Can a water truck reach the community storage point?", ["No"]),
    ("i4", "WAF", "Access", "Access by 4WD track, boat or foot only", "places", "LG1. Access to the community now", ["Track (4WD only)", "Boat only", "Foot only"]),
]
def _grouped(lst):
    """Keep each sector's indicators together, and within a sector each group together (first-appearance order)."""
    secs, out = [], []
    for x in lst:
        if x[1] not in secs:
            secs.append(x[1])
    for sec in secs:
        xs = [x for x in lst if x[1] == sec]
        grps = []
        for x in xs:
            if x[2] not in grps:
                grps.append(x[2])
        out += [x for g in grps for x in xs if x[2] == g]
    return out


IND = _grouped(IND)
SECTORS = {"WASH": "WASH", "HEALTH": "Health", "EDU": "Education", "FSL": "Food security and livelihoods",
           "SP": "Safety and protection", "WAF": "Infrastructure (power and access)"}


def km(a, b, c, d):
    r = math.pi / 180
    return 6371 * 2 * math.asin(math.sqrt(math.sin((c - a) * r / 2) ** 2 + math.cos(a * r) * math.cos(c * r) * math.sin((d - b) * r / 2) ** 2))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--asof", required=True)
    ap.add_argument("--title", default="", help="Drive file title of the export")
    a = ap.parse_args()
    from openpyxl import load_workbook
    ws = load_workbook(a.xlsx, read_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    hdr = [str(h or "") for h in next(it)]
    rows = [r for r in it if any(v not in (None, "") for v in r)]

    def col(prefix, after=0):
        for i, h in enumerate(hdr):
            if i >= after and h.startswith(prefix) and "/" not in h[len(prefix):len(prefix) + 2]:
                return i
        raise SystemExit(f"column not found: {prefix}")
    C = {n: col(p) for n, p in [("div", "Division"), ("code", "community_code"), ("nm17", "Community (all NDMO localities"),
                                ("nm18", "Name of the community (not in the NDMO"), ("cname", "community_name"),
                                ("lat", "_GPS location of this unit_latitude"), ("lon", "_GPS location of this unit_longitude")]}
    D = read_D()
    P = D["assess"]["pts"]
    byid = {p["id"]: p for p in P}
    byname = collections.defaultdict(list)
    for p in P:
        byname[p["name"].strip().lower()].append(p)
    geo = [p for p in P if p.get("lat") is not None]

    def match(r):
        dv = r[C["div"]]
        if r[C["code"]] in byid:
            return byid[r[C["code"]]]
        for c in ("nm17", "nm18", "cname"):
            v = r[C[c]]
            if v and v != "Not in list – type the name":
                ps = byname.get(str(v).strip().lower()) or []
                ps = [p for p in ps if not dv or p["div"] == dv] or ps
                if ps:
                    return ps[0]
        try:
            la, lo = float(r[C["lat"]]), float(r[C["lon"]])
        except (TypeError, ValueError):
            return None
        best = min(((km(la, lo, p["lat"], p["lon"]), p) for p in geo if not dv or p["div"] == dv), default=(None, None), key=lambda x: x[0])
        return best[1] if best[0] is not None and best[0] <= 2 else None

    cols = {}
    for k, sec, grp, lab, unit, q, bad in IND:
        cols[k] = col(q)
    pts = collections.defaultdict(dict)
    div = {k: collections.defaultdict(lambda: [0, 0]) for k, *_ in IND}
    place_f1 = collections.defaultdict(dict)  # (k, place) -> bad?
    unmatched = 0
    for r in rows:
        p = match(r)
        if p is None:
            unmatched += 1
        dv = r[C["div"]] or (p["div"] if p else None)
        for k, sec, grp, lab, unit, q, bad in IND:
            v = r[cols[k]]
            if v in (None, ""):
                continue
            if bad in ("NUM>0", "NUM==0"):
                try:
                    isbad = float(v) > 0 if bad == "NUM>0" else float(v) == 0
                except (TypeError, ValueError):
                    continue
            else:
                s = str(v).strip()
                if NA.match(s):
                    continue
                isbad = s in bad
            if p is not None:
                c = pts[p["id"]].setdefault(k, [0, 0])
                c[0] += isbad; c[1] += 1
            if unit == "places":
                key = p["id"] if p is not None else f"row{id(r)}"
                place_f1[(k, dv)][key] = place_f1[(k, dv)].get(key, False) or isbad
            elif dv:
                div[k][dv][0] += isbad; div[k][dv][1] += 1
    for (k, dv), places in place_f1.items():
        if dv:
            div[k][dv][0] += sum(places.values()); div[k][dv][1] += len(places)
    # health facilities assessed (F5 forms) – one row per form, for the Health tab map and table
    hfc = {n: col(q) for n, q in [("name", "Health facility name"), ("type", "Type of facility"), ("src", "Main water source for the facility"),
                                   ("today", "Is water available from this source on the premises today?"),
                                   ("days", "HE7. If no rain falls and no water is delivered, how long will the facility's wa"),
                                   ("svc", "HE7. Which services have been reduced or stopped because of water shortage?"),
                                   ("soap", "Are soap and water (or hand rub) available at points of care?"),
                                   ("power", "HE8. Does the facility have backup power?"), ("cold", "HE8. Is the cold chain working?"),
                                   ("oos", "HE9. Which of these are out of stock?"),
                                   ("date", "Date of assessment")]}
    hf = []
    for r in rows:
        if r[hfc["type"]] in (None, "") and r[hfc["name"]] in (None, ""):
            continue
        p = match(r)
        try:
            la, lo = float(r[C["lat"]]), float(r[C["lon"]])
        except (TypeError, ValueError):
            la, lo = (p.get("lat"), p.get("lon")) if p else (None, None)
        clean = lambda v: re.sub(r"\+?\d[\d\s-]{6,}\d", "[number removed]", str(v)).strip() if v not in (None, "") else ""
        d = r[hfc["date"]]
        hf.append({"name": clean(r[hfc["name"]]) or "Health facility (name not recorded)", "type": clean(r[hfc["type"]]),
                   "place": p["name"] if p else "", "pid": p["id"] if p else None, "div": r[C["div"]] or (p["div"] if p else ""),
                   "lat": la, "lon": lo, "date": str(d)[:10] if d else "", "src": clean(r[hfc["src"]]), "today": clean(r[hfc["today"]]),
                   "days": clean(r[hfc["days"]]), "svc": clean(r[hfc["svc"]]), "soap": clean(r[hfc["soap"]]), "power": clean(r[hfc["power"]]),
                   "cold": clean(r[hfc["cold"]]), "oos": clean(r[hfc["oos"]])})  # staff free text left out: it can name patients
    D["assess"]["hf"] = hf
    D["assess"]["sec"] = {
        "asof": a.asof, "src": f"Joint Multisectoral Drought Assessment – KoBo export {a.asof}" + (f" ({a.title})" if a.title else ""),
        "forms": len(rows), "unmatched": unmatched, "sectors": SECTORS,
        "ind": [{"k": k, "sec": sec, "grp": grp, "label": lab, "unit": unit, "q": q, "bad": {"NUM>0": "ticked", "NUM==0": "'None reduced' not ticked"}.get(bad, bad) if isinstance(bad, str) else bad}
                for k, sec, grp, lab, unit, q, bad in IND],
        "div": {k: dict(v) for k, v in div.items()},
        "pts": dict(pts)}
    write_D(D)
    out = {"forms": len(rows), "matched_places": len(pts), "rows_not_matched_to_a_place": unmatched, "health_facility_forms": len(hf)}
    for k, sec, grp, lab, unit, q, bad in IND:
        t = [sum(x[0] for x in div[k].values()), sum(x[1] for x in div[k].values())]
        out[k] = f"{sec} · {lab}: {t[0]} of {t[1]} {unit}"
    import json
    print(json.dumps(out, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    sys.exit(main())
