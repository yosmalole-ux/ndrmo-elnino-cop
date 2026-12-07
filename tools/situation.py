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
    C, R, A = D["cart"], D["req"], D["res"]["asg"]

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
    as_card = {"target": tgt, "done": done, "places": len(AS["pts"]), "named": named, "forms": AS["forms"],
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

    # ---- what the DivEOCs report themselves (kept from the last run; added to from reports)
    old = D.get("situ") or {}
    reported = old.get("reported") or [
        ["Western", "Ra: 97 of 105 identified communities covered by carting (9 trucks: 5 WAF, 4 Fiji Water Foundation)", "Western SitRep No. 24, 6 Dec"],
        ["Western", "Nadroga/Navosa: 272 communities depend on routine carting; 134 mainland communities awaiting delivery; 428 requests", "Western SitRep No. 24, 6 Dec"],
        ["Western", "WAF West: 477 of 640 service requests facilitated on 6 Dec, 163 pending (Nadi 90)", "Western SitRep No. 24, 6 Dec"],
        ["Northern", "WAF carted 2,983,000 L to 506 communities, 30 Nov–3 Dec; 121 of 139 Red sites not on the WAF schedule", "Northern Update No. 41, 6 Dec; NEOC PM handover, 6 Dec"],
        ["Northern", "MLC Vatulawa: 1,472,191 L to 24 communities by sea", "Northern Update No. 41, 6 Dec"],
        ["Central", "CCD: 8 carting deliveries on 6 Dec; 40 of 80 requests since 22 Nov still pending", "Central Situational Update 22, 6 Dec"],
        ["Eastern", "Bottled water landed at Batiki, Cicia and Namuka; Kokomo barge 90,000 L to Dravuni (Kadavu)", "Eastern DivEOC update, 6 Dec"],
    ]

    D["situ"] = {"asof": a.asof, "served": sv, "land": land_card, "sea": sea_card, "bottled": bott_card,
                 "tanks": tank_card, "bh": bh_card, "assess": as_card, "needs": needs, "reported": reported,
                 "def": ("Communities served = distinct communities or sites that have received emergency water at least once "
                         "since 30 Oct by land carting, sea carting or bottled water, each counted once. Land carting counts "
                         "WAF carting places matched to a village, settlement or named site; district-level entries and WAF "
                         "reservoirs are left out because they serve an unknown number of communities. DivEOC figures below "
                         "count different things and are shown as reported, not added up.")}
    write_D(D)
    print(json.dumps({"served": sv["all"], "land": sv["land"]["All"], "sea": sv["sea"]["All"], "bottled": sv["bottled"]["All"],
                      "in_more_than_one": sv["both"], "recent": sv["recent"], "recent_to": sv["recent_to"], "open_carting": sv["open"],
                      "excluded": sv["excluded"], "trips": land_card["trips"], "bottled_card": bott_card, "tanks": {k: v for k, v in tank_card.items() if k != "bydiv"},
                      "bh": bh_card, "assess": as_card}, ensure_ascii=False, indent=1))


def sv_to(d):
    return f"{d.day} {d.strftime('%b')}" if d else ""


if __name__ == "__main__":
    main()
