#!/usr/bin/env python3
"""Situation update tab (agreed with Yos on 7 Dec 2026): the national snapshot cards of the NEOC
Situation Update, plus "communities served".

Worked out only from data already in the dashboard (D), so every scheduled run can refresh it:
    python3 tools/situation.py --asof "7 Dec 2026 PM"
Writes D.situ and prints a short report.

Communities served = distinct communities or sites that received emergency water at least once since
30 Oct by land carting, sea carting or bottled water, each counted once (same name in the same
division counted once).
  - Land: WAF carting places (D.cart.pts) matched to a village/settlement or a named site (school,
    borehole); district-level entries and WAF reservoirs/plants are left out of the count because
    they serve an unknown number of communities.
  - Sea: localities in the NDMO ArcGIS maritime layer (D.cart.mar.rows).
  - Bottled water: Delivery rows (D.res.asg) with item "Bottled water (cartons)" and status Delivered.
  - "Last 14 days": land places whose last WAF delivery falls within 14 days of the place-matching
    date (D.cart.pts "last"); sea and bottled-water records carry no reliable date, so they are not
    in this figure.
Open carting requests = distinct places with an Open or In progress "Water carting (L)" request.
Run automatically at the end of tools/command_brief.py (same --asof), so each scheduled run refreshes it.
"""
import argparse, datetime as dt, json, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from im_sync import read_D, write_D

DIVS = ["Western", "Northern", "Central", "Eastern"]
MON = {m: i + 1 for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split())}
LAND_OK = {"Village / settlement", "Approximate – same name as a school, borehole or WAF site"}
STOP = {"village", "vill", "settlement", "sett", "community", "com", "the"}


def key(name, div):
    s = re.sub(r"\(.*?\)", " ", str(name or "").lower())
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    w = [x for x in s.split() if x not in STOP]
    return (div or "", " ".join(w))


def pdate(s, year=2026):
    m = re.match(r"(\d{1,2}) (\w{3})", str(s or ""))
    if not m or m.group(2) not in MON:
        return None
    return dt.date(year, MON[m.group(2)], int(m.group(1)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--asof", required=True)
    a = ap.parse_args()
    D = read_D()
    C, R, A = D["cart"], D["req"] + D.get("creq", []), D["res"]["asg"] + D.get("cdel", [])

    # ---- communities served
    land = [p for p in C["pts"] if p.get("lvl") in LAND_OK]
    excl = [p for p in C["pts"] if p.get("lvl") not in LAND_OK]
    dates = [pdate(p.get("last")) for p in C["pts"] if pdate(p.get("last"))]
    to = max(dates) if dates else None
    sea = C["mar"]["rows"]
    bott = [x for x in A if x.get("item") == "Bottled water (cartons)" and x.get("status") == "Delivered"]
    reqdiv = {r["ref"]: r.get("div") for r in R}

    served = {}  # key -> set of means
    recent = set()
    for p in land:
        k = key(p["name"], p.get("div"))
        served.setdefault(k, set()).add("land")
        d = pdate(p.get("last"))
        if to and d and (to - d).days < 14:
            recent.add(k)
    for r in sea:
        served.setdefault(key(r["loc"], r.get("div")), set()).add("sea")
    for x in bott:
        div = x.get("div") or reqdiv.get(x.get("qref") or "", "") or ""
        served.setdefault(key(x["to"], div), set()).add("bottled")

    # ---- Community Water Status (the 913 communities the divisions reported; D.comm): which of them have
    # been served – same name in the same division, or a land/sea carting point of that division within 1 km
    import math
    pts = [(p.get("div"), p.get("lat"), p.get("lon")) for p in land if p.get("lat") is not None] + \
          [(r.get("div"), r.get("lat"), r.get("lon")) for r in sea if r.get("lat") is not None]
    def near(div, lat, lon):
        for d, a2, o2 in pts:
            if d == div and abs(a2 - lat) < 0.012 and abs(o2 - lon) < 0.012:
                dy = (a2 - lat) * 111.0; dx = (o2 - lon) * 111.0 * math.cos(math.radians(lat))
                if dx * dx + dy * dy <= 1.0:
                    return True
        return False
    CWS_ST = ["Source failed / no water", "Critical", "Approaching critical", "Normal", "No data"]
    cws = {d: {"n": 0, "served": 0, "st": {s: 0 for s in CWS_ST}, "st_served": {s: 0 for s in CWS_ST}} for d in DIVS + ["All"]}
    dates = []
    for c in D.get("comm") or []:
        d = c.get("division")
        if d not in DIVS:
            continue
        st = c.get("status") if c.get("status") in CWS_ST else "No data"
        hit = key(c.get("community"), d) in served or (c.get("lat") is not None and near(d, c["lat"], c["lon"]))
        for g in (d, "All"):
            cws[g]["n"] += 1; cws[g]["st"][st] += 1
            if hit:
                cws[g]["served"] += 1; cws[g]["st_served"][st] += 1
        if c.get("date"):
            dates.append(c["date"])
    cws_info = {"by": cws, "asof": "latest division reports to 26 Nov" if "26 Nov" in dates else "",
                "note": "Communities on the Community Water Status list (as reported by the divisions) that match a place "
                        "served – same name in the same division, or a land or sea carting point of that division within 1 km. "
                        "The list itself has no 'water received' field."}

    opencart = set()
    for r in R:
        if r.get("item") == "Water carting (L)" and r.get("rstat") in ("Open", "In progress"):
            opencart.add(key(r.get("name"), r.get("div")))

    def bydiv(keys):
        o = {d: 0 for d in DIVS}
        for k in keys:
            if k[0] in o:
                o[k[0]] += 1
        o["All"] = len(keys)
        return o

    sv = {
        "all": bydiv(served),
        "land": bydiv([k for k, v in served.items() if "land" in v]),
        "sea": bydiv([k for k, v in served.items() if "sea" in v]),
        "bottled": bydiv([k for k, v in served.items() if "bottled" in v]),
        "both": len([k for k, v in served.items() if len(v) > 1]),
        "recent": bydiv(recent),
        "recent_to": f"{to.day} {to.strftime('%b')}" if to else "",
        "open": bydiv(opencart),
        "excluded": {"district": sum(1 for p in excl if p.get("lvl") == "District / area"),
                     "waf": sum(1 for p in excl if p.get("lvl") == "WAF reservoir / plant")},
        "land_src": f"WAF Water Cart Master Sheet – carting matched to places, {C['sum'].get('first','')}–{sv_to(to)}",
        "sea_src": f"NDMO ArcGIS water carting layer, {C['mar'].get('asof','')}",
    }

    # ---- land carting totals, trips from the WAF station-day Delivery rows
    waf_rows = [x for x in A if x.get("wkey") and x.get("status") == "Delivered"]
    trips = 0
    for x in waf_rows:
        m = re.search(r"([\d,]+(?:\.\d+)?) trips?", x.get("means") or "")
        if m:
            trips += float(m.group(1).replace(",", ""))
    S = C["sum"]
    land_card = {"L": S["total"], "first": S["first"], "last": S["last"], "byreg": S["byreg"],
                 "trips": round(trips) if trips else None}
    sea_card = {"L": sum(r.get("L") or 0 for r in sea), "n": len(sea), "asof": C["mar"].get("asof", ""),
                "bydiv": {d: sum(r.get("L") or 0 for r in sea if r.get("div") == d) for d in DIVS}}

    # ---- bottled water
    def qsum(rows):
        return sum(x.get("qn") or 0 for x in rows)
    bw_req = [r for r in R if r.get("item") == "Bottled water (cartons)" and r.get("rstat") in ("Open", "In progress")]
    bw_plan = [x for x in A if x.get("item") == "Bottled water (cartons)" and x.get("status") in ("Planned", "Dispatched")]
    bott_card = {"landed": qsum(bott), "places": [x["to"] for x in bott], "planned": qsum(bw_plan),
                 "requested": qsum(bw_req)}

    # ---- tanks
    tk = [r for r in R if r.get("item") in ("Tank 5,000 L", "Tank 10,000 L") and r.get("rstat") in ("Open", "In progress")]
    tk_del = [x for x in A if x.get("item") in ("Tank 5,000 L", "Tank 10,000 L") and x.get("status") == "Delivered"]
    tank_card = {"requested": qsum(tk), "communities": len({key(r.get("name"), r.get("div")) for r in tk}),
                 "delivered": qsum(tk_del), "bydiv": {d: qsum([r for r in tk if r.get("div") == d]) for d in DIVS}}

    # ---- boreholes (MRD Deployment 1)
    B = D["bhdeploy"]["sites"]
    def bstate(s):
        t = (s.get("status") or "").lower()
        if "complete" in t and "completion" not in t and "completing" not in t and "frame complete" not in t:
            return "done"
        if any(w in t for w in ("under way", "laid", "on site", "completing", "footing")):
            return "works"
        if any(w in t for w in ("departed", "depart", "team")):
            return "teams"
        return "not"
    bs = [bstate(s) for s in B]
    bh_card = {"n": len(B), "works": bs.count("works"), "done": bs.count("done"), "teams": bs.count("teams"),
               "not": bs.count("not"), "asof": D["bhdeploy"].get("asof", "")}

    # ---- joint assessment
    AS = D["assess"]
    tgt = sum(r[2] for r in AS["prog"] if isinstance(r[2], (int, float)))
    done = sum(min(r[3], r[2]) for r in AS["prog"] if isinstance(r[2], (int, float)) and r[2])
    named = sum(1 for p in AS["pts"] if p.get("named"))
    as_card = {"communities": named, "unrec": len(AS["pts"]) - named, "target": tgt, "done": done, "places": len(AS["pts"]), "named": named, "forms": AS["forms"],
               "asof": AS["asof"],
               "low": sum(1 for p in AS["pts"] if (p.get("days") or "").startswith(("0 days", "1–7", "8–14"))),
               "empty": sum(1 for p in AS["pts"] if (p.get("days") or "").startswith("0 days"))}

    # ---- needs from the tracker (open or in progress)
    def nd(items):
        rows = [r for r in R if r.get("item") in items and r.get("rstat") in ("Open", "In progress")]
        o = {d: len({key(r.get("name"), d) for r in rows if r.get("div") == d}) for d in DIVS}
        o["All"] = sum(o.values())
        return o
    needs = [["Water carting – places", nd(["Water carting (L)"])],
             ["Water tanks – places", nd(["Tank 5,000 L", "Tank 10,000 L"])],
             ["Boreholes and pumps – places", nd(["Borehole / pump"])],
             ["Bottled water, tablets, kits, containers – places",
              nd(["Bottled water (cartons)", "Purification tablets", "Hygiene kit", "Collapsible container"])],
             ["Fuel, vehicles and funds – requests", nd(["Fuel (L)", "Vehicle", "Funds (FJD)"])],
             ["Other – places", nd(["Other"])]]

    # ---- what the DivEOCs report themselves: the division bullets of the command brief (D.cmd.text.divs),
    # which each run refreshes from the newest DivEOC reports
    reported = []
    for d in DIVS:
        x = (D["cmd"]["text"].get("divs") or {}).get(d) or {}
        for bl in x.get("b") or []:
            reported.append([d, bl, x.get("src", "")])

    D["situ"] = {"asof": a.asof, "served": sv, "cws": cws_info, "land": land_card, "sea": sea_card, "bottled": bott_card,
                 "tanks": tank_card, "bh": bh_card, "assess": as_card, "needs": needs, "reported": reported,
                 "def": ("Communities served = distinct communities or sites that have received emergency water at least once "
                         "since 30 Oct by land carting, sea carting or bottled water, each counted once. Land carting counts "
                         "WAF carting places matched to a village, settlement or named site; district-level entries and WAF "
                         "reservoirs are left out because they serve an unknown number of communities. DivEOC figures below "
                         "count different things and are shown as reported, not added up.")}
    write_D(D)
    print(json.dumps({"served": sv["all"], "land": sv["land"]["All"], "sea": sv["sea"]["All"], "bottled": sv["bottled"]["All"],
                      "in_more_than_one": sv["both"], "cws_all": cws["All"], "cws_div": {d: [cws[d]["n"], cws[d]["served"]] for d in DIVS}, "recent": sv["recent"], "recent_to": sv["recent_to"], "open_carting": sv["open"],
                      "excluded": sv["excluded"], "trips": land_card["trips"], "bottled_card": bott_card, "tanks": {k: v for k, v in tank_card.items() if k != "bydiv"},
                      "bh": bh_card, "assess": as_card}, ensure_ascii=False, indent=1))


def sv_to(d):
    return f"{d.day} {d.strftime('%b')}" if d else ""


if __name__ == "__main__":
    main()
