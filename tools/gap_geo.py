#!/usr/bin/env python3
"""Place requests, deliveries and assessment points for the COP map's gap layers (D.gapgeo).

The Requests and gaps tab works out the gaps (requested - delivered) live in the page from
D.req and D.res.asg. Where each one sits on the map comes from D.gapgeo, filled by this script:

  D.gapgeo.q[REQ-xxxx] = [lat, lon, source, matched name, district]
  D.gapgeo.d[DEL-xxxx] = [lat, lon, source, matched name, district]
  D.gapgeo.a[Axxxx]    = district   (joint assessment point -> district, used in the district pop-ups)

How a place is found (first that works), always within the request's own division:
  1. tracker           - the request's own lat/lon
  2. sites             - a mapped site (D.sites) with the same name
  3. community list    - the community water status list (D.comm)
  4. joint assessment  - an assessment point (D.assess.pts)
  5. maritime layer    - the NDMO ArcGIS maritime carting layer (D.cart.mar.rows)
  6. WAF carting       - a WAF carting place or focus area (D.cart.pts) - approximate
  7. island or district centre (approximate) - the name or area is a district (tikina) or island
Names are compared on their core words (village, settlement, school, ... removed); a name with
several places ("A / B and C") is tried part by part. If one name matches places more than 5 km
apart, it is left unplaced (ambiguous) rather than guessed.
District = the district polygon (D.dist) holding the point; with no point, a district named in
the request's area or name.

Existing entries are kept (they may have been checked by hand); entries with no position are
tried again each run, so new reference data can place them later. --rebuild recomputes all.

  python3 tools/gap_geo.py            # fill in what is missing, write index.html, print a report
  python3 tools/gap_geo.py --dry      # report only
  python3 tools/gap_geo.py --check    # compare the script with the existing entries (no write)
"""
import argparse, json, math, os, re, sys, unicodedata
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from im_sync import read_D, write_D

GENERIC = {"tikina", "district", "village", "vill", "villages", "area", "settlement", "settlements", "sett",
           "community", "communities", "the", "of", "and", "at", "in", "to", "primary", "secondary", "school",
           "schools", "college", "high", "health", "centre", "center", "nursing", "station", "hc", "ns", "ps",
           "dist", "sch", "ece", "kindergarten", "kindy", "infant", "memorial", "public", "govt", "government",
           "further", "request", "requests", "households", "household", "hh", "residents", "farm", "farmers",
           "no", "lot", "road", "rd", "upper", "lower", "new", "old", "island", "is", "isl", "p", "phase",
           "home", "homes", "church", "hall", "police", "post", "jetty", "water", "tank", "tanks", "carting",
           "people", "families", "family", "nearby", "surrounding", "areas", "subdivision", "estate",
           "vllge", "vilage", "vlg", "sttlmnt", "settlmnt", "settlment", "setlmnt", "sttl", "stlmnt", "prim",
           "pri", "sec", "jnr", "junior", "gvnmt", "provincial", "office", "eoc"}


def words(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"\(.*?\)", " ", s)
    return [w for w in re.sub(r"[^a-z ]", " ", s).split() if w]


def core(s):
    return " ".join(w for w in words(s) if w not in GENERIC and len(w) > 1)


def dnorm(s):  # district name key, as gnorm() in the page
    return " ".join(w for w in words(s) if w not in {"tikina", "district", "village", "area"})


def parts(name):
    out = [name]
    for p in re.split(r"\s*(?:/|,|;|&|\band\b|\+| – | - )\s*", str(name or "")):
        if p and p != name:
            out.append(p)
    return out


def lon360(x):
    return None if x is None else (x + 360 if x < 0 else x)


def km(a, b):
    dy = (a[0] - b[0]) * 111.0
    dx = (a[1] - b[1]) * 111.0 * math.cos(math.radians(a[0]))
    return math.hypot(dx, dy)


def rings(g):
    return [g["coordinates"]] if g["type"] == "Polygon" else g["coordinates"]


def inside(pt, poly):
    x, y = pt
    ok = False
    for ring in poly[:1]:
        j = len(ring) - 1
        for i in range(len(ring)):
            xi, yi = ring[i][0], ring[i][1]
            xj, yj = ring[j][0], ring[j][1]
            if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi:
                ok = not ok
            j = i
    if ok:
        for hole in poly[1:]:
            if inside(pt, [hole]):
                return False
    return ok


class Places:
    def __init__(self, D):
        self.D = D
        self.dist = []
        for f in D["dist"]["features"]:
            p = f["properties"]
            polys = rings(f["geometry"])
            xs = [c[0] for poly in polys for c in poly[0]]
            ys = [c[1] for poly in polys for c in poly[0]]
            self.dist.append((p["name"], p.get("division"), polys, (min(xs), max(xs), min(ys), max(ys))))
        self.distn = {}
        for name, div, polys, bb in self.dist:
            k = dnorm(name)
            if k not in self.distn or "(" not in name:
                self.distn[k] = name
        self.distdiv = {name: div for name, div, _, _ in self.dist}
        self.distprov = {f["properties"]["name"]: f["properties"].get("province") or "" for f in D["dist"]["features"]}
        self.centre = {name: ((bb[2] + bb[3]) / 2, (bb[0] + bb[1]) / 2) for name, div, polys, bb in self.dist}
        # gazetteer: source -> core name -> [(lat, lon, label, div)]
        self.gaz = {}
        def add(src, name, lat, lon, div, label=None, prov=None):
            if lat is None or lon is None or not name:
                return
            k = core(name)
            if not k:
                return
            self.gaz.setdefault(src, {}).setdefault(k, []).append((lat, lon360(lon), label or str(name), div, prov))
        for s in D.get("sites") or []:
            add("sites", s.get("name"), s.get("lat"), s.get("lon"), s.get("div"))
        for c in D.get("comm") or []:
            add("community list", c.get("community"), c.get("lat"), c.get("lon"), c.get("division"), prov=c.get("province"))
        for p in (D.get("assess") or {}).get("pts") or []:
            add("joint assessment", p.get("name"), p.get("lat"), p.get("lon"), p.get("div"), prov=p.get("area"))
        for r in ((D.get("cart") or {}).get("mar") or {}).get("rows") or []:
            add("maritime layer", r.get("loc"), r.get("lat"), r.get("lon"), r.get("div"))
        for p in (D.get("cart") or {}).get("pts") or []:
            lab = p.get("log") or p.get("name")
            for n in [p.get("name"), p.get("log")]:
                add("WAF carting", n, p.get("lat"), p.get("lon"), p.get("div"), lab)
            for n in p.get("fa") or []:  # places named in the focus areas of trips to this point
                for q in parts(n):
                    add("WAF focus area", q, p.get("lat"), p.get("lon"), p.get("div"), lab)

    def district_of(self, lat, lon):
        if lat is None:
            return ""
        pt = (lon360(lon), lat)
        for name, div, polys, bb in self.dist:
            if bb[0] <= pt[0] <= bb[1] and bb[2] <= pt[1] <= bb[3]:
                if any(inside(pt, poly) for poly in polys):
                    return name
        return ""

    def district_named(self, *texts, div=None):
        for t in texts:
            for p in parts(t):
                k = dnorm(p)
                n = self.distn.get(k)
                if n and (not div or self.distdiv.get(n) in (None, div)):
                    return n
        return ""

    def lookup(self, name, div, prov=None):
        pv = core(prov) if prov else ""
        for src in ["sites", "community list", "joint assessment", "maritime layer", "WAF carting", "WAF focus area"]:
            g = self.gaz.get(src, {})
            for p in parts(name):
                k = core(p)
                if not k or len(k) < 4:
                    continue
                hits = [h for h in g.get(k, []) if not div or not h[3] or h[3] == div
                        or (div == "Central" and h[3] in ("Central", "Eastern", "Central / Eastern"))
                        or (div == "Eastern" and h[3] in ("Central", "Eastern", "Central / Eastern"))]
                if pv:
                    def same_prov(h):
                        hp = h[4] or self.distprov.get(self.district_of(h[0], h[1]), "")
                        if not hp:
                            return True
                        hp = core(hp)
                        return hp == pv or pv in hp or hp in pv
                    hits = [h for h in hits if same_prov(h)]
                if not hits:
                    continue
                # group hits lying within 5 km of each other
                groups = []
                for h in hits:
                    for gr in groups:
                        if km(gr[0][:2], h[:2]) <= 5:
                            gr.append(h); break
                    else:
                        groups.append([h])
                groups.sort(key=len, reverse=True)
                if len(groups) > 1 and (src != "WAF focus area" or len(groups[0]) == len(groups[1])):
                    return ("ambiguous", src, p, len(hits))
                h = groups[0][0]
                tag = "WAF carting" if src == "WAF focus area" else src
                return (round(h[0], 5), round(h[1], 5), tag, h[2])
        return None

    def place(self, name, area, div, lat=None, lon=None, prov=None):
        """[lat, lon, source, label, district] plus a note ('' / 'ambiguous ...' / 'not found')."""
        if lat is not None and lon is not None:
            lon = lon360(lon)
            d = self.district_of(lat, lon) or self.district_named(area, name, div=div)
            return [lat, lon, "tracker", "", d], ""
        hit = self.lookup(name, div, prov)
        if hit and hit[0] == "ambiguous":
            d = self.district_named(area, div=div)
            return [None, None, "", "", d], f"ambiguous: '{hit[2]}' matches {hit[3]} places over 5 km apart in {hit[1]}"
        if hit:
            lat, lon, src, lab = hit
            d = self.district_of(lat, lon) or self.district_named(area, name, div=div)
            return [lat, lon, src, lab, d], ""
        d = self.district_named(name, div=div)
        if d:
            c = self.centre[d]
            return [round(c[0], 5), round(c[1], 5), "island or district centre (approximate)", d, d], ""
        d = self.district_named(area, div=div)
        if d:
            return [None, None, "", "", d], "district only (from the area)"
        return [None, None, "", "", ""], "not found"


def run(D, rebuild=False, check=False):
    P = Places(D)
    G = D.setdefault("gapgeo", {})
    for k in ("q", "d", "a"):
        G.setdefault(k, {})
    rep = {"requests": {"new_placed": [], "new_district_only": [], "unplaced": [], "re_placed": []},
           "deliveries": {"new_placed": [], "unplaced": []}, "assess_added": 0, "check": None}
    if check:
        same = diff = 0
        ex = []
        for r in D["req"]:
            old = G["q"].get(r["ref"])
            if not old or old[0] is None:
                continue
            new, _ = P.place(r.get("name"), r.get("area"), r.get("div"), r.get("lat"), r.get("lon"), r.get("prov"))
            if new[0] is not None and km((old[0], old[1]), (new[0], new[1])) < 5:
                same += 1
            else:
                diff += 1
                if len(ex) < 15:
                    ex.append((r["ref"], r.get("name"), old[2], old[3], new[2], new[3]))
        rep["check"] = {"agree": same, "differ": diff, "examples": ex}
        return rep
    for r in D["req"]:
        ref = r["ref"]
        old = G["q"].get(ref)
        if old and old[0] is not None and not rebuild and not (r.get("lat") is not None and old[2] != "tracker"):
            continue
        new, why = P.place(r.get("name"), r.get("area"), r.get("div"), r.get("lat"), r.get("lon"), r.get("prov"))
        if old and old[0] is None and new[0] is None and not new[4] and old[4]:
            new[4] = old[4]
        if new[0] is not None:
            (rep["requests"]["re_placed"] if old else rep["requests"]["new_placed"]).append(f"{ref} {r.get('name')} -> {new[2]} ({new[4]})")
        elif not old:
            (rep["requests"]["new_district_only"] if new[4] else rep["requests"]["unplaced"]).append(
                f"{ref} {r.get('name')} ({r.get('div')}, {r.get('area') or r.get('prov') or 'no area'})" + (f" – {why}" if why else ""))
        if not old or new != old:
            G["q"][ref] = new
    for a in (D.get("res") or {}).get("asg") or []:
        if re.match(r"WAF Water Cart Master", a.get("src") or "") or a.get("status") == "Cancelled":
            continue
        old = G["d"].get(a["id"])
        if old and old[0] is not None and not rebuild:
            continue
        if a.get("qref") and G["q"].get(a["qref"], [None])[0] is not None and not old:
            continue  # the page falls back to the request's own position
        new, why = P.place(a.get("to"), "", a.get("div"))
        if new[0] is not None:
            rep["deliveries"]["new_placed"].append(f"{a['id']} {a.get('to')} -> {new[2]}")
        elif not old:
            rep["deliveries"]["unplaced"].append(f"{a['id']} {a.get('to')}")
        if not old or new != old:
            G["d"][a["id"]] = new
    for p in (D.get("assess") or {}).get("pts") or []:
        if p.get("rid") in G["a"] and not rebuild:
            continue
        d = P.district_of(p.get("lat"), p.get("lon")) or P.district_named(p.get("tik"), p.get("area"), div=p.get("div"))
        if d:
            G["a"][p["rid"]] = d
            rep["assess_added"] += 1
    placed = sum(1 for r in D["req"] if (G["q"].get(r["ref"]) or [None])[0] is not None)
    dist_only = sum(1 for r in D["req"] if (G["q"].get(r["ref"]) or [None])[0] is None and (G["q"].get(r["ref"]) or [None] * 5)[4])
    rep["totals"] = {"requests": len(D["req"]), "placed": placed, "district_only": dist_only,
                     "not_on_map": len(D["req"]) - placed - dist_only}
    return rep


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--rebuild", action="store_true")
    ap.add_argument("--asof")
    a = ap.parse_args()
    D = read_D()
    rep = run(D, rebuild=a.rebuild, check=a.check)
    changed = any(rep["requests"][k] for k in rep["requests"]) or rep["deliveries"]["new_placed"] or rep["assess_added"]
    if not a.dry and not a.check and changed:
        if a.asof:
            D["gapgeo"]["asof"] = a.asof
        write_D(D)
    print(json.dumps(rep, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
