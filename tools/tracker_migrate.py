#!/usr/bin/env python3
"""One-off (re-runnable) migration of D.req / D.res for the new Requests, Resources and
Offers Tracker layout: standard Item + number + unit on requests, resources and deliveries.
Only fills fields that are missing, so running it again changes nothing.

Item list (Yos, 3 Dec 2026): see ITEMS. Small tanks (under 4,500 L) and anything that does not
fit go to "Other" with the size kept in the as-reported text.
"""
import json, re, sys

ITEMS = ["Water carting (L)", "Tank 5,000 L", "Tank 10,000 L", "Collapsible container",
         "Bottled water (cartons)", "Purification tablets", "Hygiene kit", "Fuel (L)",
         "Funds (FJD)", "Borehole / pump", "Vehicle", "Other"]
UNIT = {"Water carting (L)": "L", "Tank 5,000 L": "tanks", "Tank 10,000 L": "tanks",
        "Collapsible container": "pieces", "Bottled water (cartons)": "cartons",
        "Purification tablets": "tablets", "Hygiene kit": "kits", "Fuel (L)": "L",
        "Funds (FJD)": "FJD", "Borehole / pump": "units", "Vehicle": "vehicles", "Other": ""}
REQ_STATUS = ["Open", "In progress", "Delivered (reported)", "Closed", "Cancelled", "Duplicate"]
DEL_STATUS = ["Planned", "Dispatched", "Delivered", "Cancelled"]
RES_TYPE = ["Stock", "Pledge/offer", "Procurement", "Asset"]
RES_STATUS = ["Available", "To confirm", "Offered", "Committed", "Used up", "Withdrawn"]
PRIORITY = ["High", "Medium", "Low"]


def num(s):
    try:
        return float(str(s).replace(",", ""))
    except ValueError:
        return None


def tank_item(size):
    if size is None:
        return None
    if size >= 9000:
        return "Tank 10,000 L"
    if 4500 <= size < 9000:
        return "Tank 5,000 L"
    return "Other"


def classify_request(r):
    req = (r.get("req") or "").lower()
    q = r.get("qty") or ""
    ql = q.lower()
    item, qn = None, None
    m = re.search(r"(\d+)\s*[×x]\s*([\d,]+)\s*l\b", ql)
    m1 = re.search(r"([\d,]{3,})\s*(l|litres|liters)\b", ql)
    if "tank" in req:
        if m:
            item, qn = tank_item(num(m.group(2))), num(m.group(1))
        elif m1:
            item, qn = tank_item(num(m1.group(1))), 1
        else:
            item = "Tank 10,000 L" if "10,000" in ql or "10000" in ql else ("Tank 5,000 L" if re.search(r"5,?[02]00", ql) else "Other")
            mm = re.search(r"(\d+)\s*(tanks?|×|x)\b", ql)
            qn = num(mm.group(1)) if mm else None
        if item == "Other":
            qn = None  # small/other tanks: count stays in the as-reported text
    elif "bottled" in req or "carton" in ql:
        item = "Bottled water (cartons)"
        mm = re.search(r"([\d,]+)\s*cartons?", ql)
        qn = num(mm.group(1)) if mm else None
    elif "carting" in req or "emergency water supply" in req or "safe drinking water" in req:
        item = "Water carting (L)"
        qn = r.get("L") or (num(m1.group(1)) if m1 else None)
    elif "borehole" in req or "pump" in req:
        item = "Borehole / pump"
        mm = re.search(r"(\d+)\s*(boreholes?|pumps?)", ql)
        qn = num(mm.group(1)) if mm else None
    elif "fuel" in req:
        item = "Fuel (L)"
        qn = num(m1.group(1)) if m1 else None
    elif "purification" in req or "puritab" in req:
        item = "Purification tablets"
    elif "hygiene" in req:
        item = "Hygiene kit"
    else:
        item = "Other"
    if isinstance(qn, float) and qn.is_integer():
        qn = int(qn)
    return item, qn


def classify_resource(a):
    t = (a.get("res") or "").lower()
    u = (a.get("unit") or "").lower()
    if u == "fjd" or "fund" in t:
        return "Funds (FJD)"
    if any(w in t for w in ("truck", "vehicle", "vessel", "barge", "boat", "tanker", "twin-cab")):
        return "Vehicle"
    if "bottled" in t:
        return "Bottled water (cartons)"
    if "purification" in t:
        return "Purification tablets"
    if "kit" in t and ("hygiene" in t or "wash" in t or "dignity" in t):
        return "Hygiene kit"
    if "collapsible" in t or "jerry" in t or ("container" in t and "storage" not in t):
        return "Collapsible container"
    if "pump" in t and "filter" not in t:
        return "Borehole / pump"
    return "Other"


def migrate(D):
    n = {"req": 0, "res": 0, "del": 0}
    for r in D["req"]:
        if "item" in r:
            continue
        item, qn = classify_request(r)
        r["item"], r["qn"], r["qu"] = item, qn, UNIT[item] if qn is not None else UNIT[item]
        st = (r.get("status") or "")
        r["pri"] = "High" if "urgent" in (st + " " + (r.get("qty") or "")).lower() else ""
        g = r.get("grp") or "Open"
        r["rstat"] = {"Delivered": "Delivered (reported)", "In progress / regular": "In progress",
                      "In progress": "In progress"}.get(g, "Open")
        r.setdefault("requester", "")
        n["req"] += 1
    for a in D["res"]["avail"]:
        if "item" in a:
            continue
        a["item"] = classify_resource(a)
        st = a.get("stype") or ""
        a["rtype"] = ("Asset" if a["item"] == "Vehicle" and "stock" in st.lower() else
                      {"Partner offer": "Pledge/offer", "Commercial / hire": "Procurement"}.get(st, "Stock"))
        a["status"] = {"Accepted": "Available", "Delivered": "Used up"}.get(a.get("status"), a.get("status") or "To confirm")
        a.setdefault("from", "")
        a.setdefault("contact", "")
        n["res"] += 1
    for i, x in enumerate(D["res"]["asg"], 1):
        if str(x.get("id", "")).startswith("DEL-"):
            continue
        old = x.get("id")
        x["id"] = f"DEL-{i:04d}"
        x["note"] = ((x.get("note") or "") + f" (was {old})").strip()
        x["status"] = {"Requested": "Planned"}.get(x.get("status"), x.get("status"))
        rq = next((r for r in D["req"] if r.get("ref") == x.get("qref")), None)
        rs = next((a for a in D["res"]["avail"] if a.get("id") == x.get("rid")), None)
        x["item"] = rq["item"] if rq and rq["item"] != "Other" else (rs["item"] if rs and rs["item"] != "Vehicle" else (rq["item"] if rq else "Other"))
        if x.get("unit") in ("vessel", "truck", "trucks") and rq:
            # a vessel/truck assignment: quantity delivered is the water, if stated
            m = re.search(r"([\d,]{3,})\s*L", x.get("purpose") or "")
            x["qn"] = num(m.group(1)) if m else None
            x["qu"] = "L" if m else ""
        else:
            x["qn"], x["qu"] = x.get("qty"), x.get("unit")
        if isinstance(x.get("qn"), float) and x["qn"].is_integer():
            x["qn"] = int(x["qn"])
        x.setdefault("means", x.get("res") if x.get("unit") == "vessel" else "")
        x.setdefault("recv", "")
        n["del"] += 1
    return n


CLOSED = ("Cancelled", "Duplicate", "Closed", "Delivered (reported)")
CAT = {"Purification tablets": "Water quality and hygiene", "Hygiene kit": "Water quality and hygiene",
       "Fuel (L)": "Logistics, equipment and emergency operations", "Vehicle": "Logistics, equipment and emergency operations",
       "Other": "Logistics, equipment and emergency operations"}
STYPE = {"Pledge/offer": "Partner offer", "Procurement": "Commercial / hire"}


def derive(D):
    """Keep the dashboard's own fields in step with the tracker fields (run after every pull).
    Requests: grp (dashboard status group) from rstat and the Delivery rows.
    Resources: cat / stype / known for rows added in the sheet; asg (committed) and rem (remaining)
    from the Delivery rows, same rule as the sheet (same Resource ID and Item, not Cancelled)."""
    dl = {}
    # Water carting requests and deliveries sit in their own sheet (D.creq / D.cdel) since 10 Dec 2026 (Yos).
    for x in D["res"]["asg"] + D.get("cdel", []):
        if x.get("status") == "Delivered" and isinstance(x.get("qn"), (int, float)):
            dl[x.get("qref")] = dl.get(x.get("qref"), 0) + x["qn"]
    for r in D["req"] + D.get("creq", []):
        st = r.get("rstat") or "Open"
        if st in ("Delivered (reported)", "Closed"):
            g = "Delivered"
        elif st in ("Cancelled", "Duplicate"):
            g = "Cancelled"
        elif st == "In progress":
            g = "In progress / regular"
        else:
            d = dl.get(r.get("ref"), 0)
            g = ("Delivered" if d and isinstance(r.get("qn"), (int, float)) and d >= r["qn"]
                 else "In progress / regular" if d else
                 ("Need reported" if r.get("grp") == "Need reported" else "Open"))
        r["grp"] = g
    for a in D["res"]["avail"]:
        if not a.get("cat"):
            a["cat"] = CAT.get(a.get("item"), "Water supply, carting and storage")
        if not a.get("stype"):
            a["stype"] = STYPE.get(a.get("rtype"), "Partner stock" if a.get("rtype") == "Stock" and "red cross" in (a.get("holder") or "").lower() else "Government stock")
        if not a.get("known"):
            a["known"] = "Yes" if isinstance(a.get("qty"), (int, float)) else "No"
        com = sum(x["qn"] for x in D["res"]["asg"] if x.get("rid") == a.get("id") and x.get("item") == a.get("item")
                  and x.get("status") != "Cancelled" and isinstance(x.get("qn"), (int, float)))
        a["asg"] = com
        a["rem"] = (max(0, a["qty"] - com) if isinstance(a.get("qty"), (int, float)) else None)
    return D


# Water carting requests and their deliveries are kept in their own IM sheet, "Water Carting Requests"
# (option 2 agreed with Yos, 10 Dec 2026). They are moved out of D.req / D.res.asg into D.creq / D.cdel;
# the rows stay in the Requests tracker (no rows are ever deleted) with status MOVED, and the sync ignores them there.
MOVED = "Moved to carting sheet"
CART = "Water carting (L)"


def split_carting(D):
    """Move water carting requests and deliveries out of the tracker lists. Returns what moved."""
    D.setdefault("creq", [])
    D.setdefault("cdel", [])
    mv = D.setdefault("moved", {"req": [], "del": [], "note": "Rows of the Requests tracker moved to the Water Carting Requests sheet"})
    out = {"req": [], "del": []}
    keep = []
    for r in D["req"]:
        if r.get("item") == CART:
            D["creq"].append(r); out["req"].append(r["ref"])
        else:
            keep.append(r)
    D["req"][:] = keep
    keep = []
    for x in D["res"]["asg"]:
        if x.get("item") == CART:
            D["cdel"].append(x); out["del"].append(x["id"])
        else:
            keep.append(x)
    D["res"]["asg"][:] = keep
    for k in ("req", "del"):
        mv[k] = sorted(set(mv[k]) | set(out[k]))
    return out


if __name__ == "__main__":
    sys.path.insert(0, __file__.rsplit("/", 1)[0])
    from im_sync import read_D, write_D
    D = read_D()
    print(migrate(D))
    derive(D)
    write_D(D)
