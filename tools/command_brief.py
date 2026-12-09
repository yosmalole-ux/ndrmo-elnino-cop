"""Command brief (COP tab "Command brief") – IAP action counts, objective ratings and proposed decisions.

Data: D.cmd in index.html
  iap      {no, issued, next, src, tracker}            the IAP the brief follows (17 until IAP 18 is issued)
  objs     [{no, name, n, done, inprog, pend, notst, overdue, auto, manual, why, rating, basis}]
  acts     [{ref, obj, short, act, lead, duew, due (YYYY-MM-DD or ""), status, prog, gap, upd, src}]
  dec      [{id, obj, ref, text, basis, status, note, auto}]   proposals for command
  tiles    computed headline figures
  text     run-written report content: base, where, divs, obj1 (sea, press), obj3, obj45, obj6, next, sources
  asof     "5 Dec 2026 PM"

Rules (agreed with Yos, 5 Dec 2026)
  * Ratings are worked out automatically every run; a rating typed in the IM sheet column "Manual rating"
    (Objectives tab of "Command Brief – IAP Tracker") wins and stays until someone clears it.
      overdue  = due date passed, status not Done, and not a recurring action (daily / weekly / ongoing) In progress
      Done     = every action Done
      Off track= at least two actions overdue or pending a decision, and they are half or more of the objective's actions
      At risk  = any overdue or pending-decision action
      On track = otherwise
  * Proposed decisions are drafted every run, one per action that is pending a decision or overdue
    (id D-<ref>), plus any the run adds from reports (id P-###). They are labelled "Proposed" for command.
    The team can set Status (Proposed / Agreed / Done / Dropped) and edit the text in the sheet; the run never
    overwrites a decision that the team has changed, never brings back a Dropped one, and marks a Proposed one
    "Lapsed" when its basis has gone (action done or no longer overdue).

Usage:  python3 tools/command_brief.py --today 2026-12-05 --asof "5 Dec 2026 PM"
"""
import argparse, json, re, datetime

P = "index.html"
REC = re.compile(r"daily|weekly|ongoing", re.I)


def load():
    t = open(P, encoding="utf-8").read()
    s = t.index("const D = ") + 10
    D, e = json.JSONDecoder().raw_decode(t, s)
    return t, s, e, D


def save(t, s, e, D):
    out = json.dumps(D, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    open(P, "w", encoding="utf-8").write(t[:s] + out + t[e:])


def overdue(a, today):
    if not a.get("due") or a.get("status") == "Done":
        return False
    if a["due"] >= today:
        return False
    if REC.search(a.get("duew") or "") and a.get("status") == "In progress":
        return False
    return True


def days_late(a, today):
    d1 = datetime.date.fromisoformat(today); d0 = datetime.date.fromisoformat(a["due"])
    return (d1 - d0).days


def run(today, asof):
    t, s, e, D = load()
    C = D["cmd"]
    acts = C["acts"]
    for a in acts:
        a["od"] = overdue(a, today)
        a["late"] = days_late(a, today) if a["od"] else 0
    for o in C["objs"]:
        A = [a for a in acts if a["obj"] == o["no"]]
        o["n"] = len(A)
        o["done"] = sum(a["status"] == "Done" for a in A)
        o["inprog"] = sum(a["status"] == "In progress" for a in A)
        o["pend"] = sum(a["status"] == "Pending decision" for a in A)
        o["notst"] = sum(a["status"] == "Not started" for a in A)
        o["overdue"] = sum(a["od"] for a in A)
        bad = [a for a in A if a["od"] or a["status"] == "Pending decision"]
        if A and o["done"] == len(A):
            auto = "Done"
        elif len(bad) >= 2 and len(bad) * 2 >= len(A):
            auto = "Off track"
        elif bad:
            auto = "At risk"
        else:
            auto = "On track"
        o["auto"] = auto
        bits = []
        if o["overdue"]:
            bits.append(f"{o['overdue']} past due ({', '.join(a['ref'] for a in A if a['od'])})")
        if o["pend"]:
            bits.append(f"{o['pend']} pending decision ({', '.join(a['ref'] for a in A if a['status']=='Pending decision')})")
        o["basis"] = "; ".join(bits) or "nothing past due or waiting on a decision"
        m = (o.get("manual") or "").strip()
        o["rating"] = m if m else auto
    # proposals
    dec = C.setdefault("dec", [])
    byid = {d["id"]: d for d in dec}
    live = set()
    for a in sorted(acts, key=lambda a: (a["status"] != "Pending decision", -a["late"], a["ref"])):
        if not (a["od"] or a["status"] == "Pending decision"):
            continue
        # IAP 17 drafts kept the id D-<ref>; from IAP 18 the IAP number is in the id (D18-<ref>) so a new IAP
        # never revives or overwrites the previous IAP's decisions (refs repeat between IAPs)
        no = C["iap"]["no"]
        did = ("D-" if no <= 17 else f"D{no}-") + a["ref"]; live.add(did)
        why = ("pending decision" if a["status"] == "Pending decision" else a["status"].lower()) + \
              (f", {a['late']} day{'s' if a['late'] != 1 else ''} past due" if a["od"] else "")
        gap = (a.get("gap") or "").strip()
        lead = "Decide" if a["status"] == "Pending decision" else "Follow up"
        useful = gap and gap != "—" and not re.match(r"(plan )?due\b", gap, re.I)
        text = f"{lead}: {a['short']}" + (f" – {gap}" if useful else "")
        basis = f"IAP {C['iap']['no']} {a['ref']} – {why} (due {a['duew']})"
        d = byid.get(did)
        if d is None:
            d = {"id": did, "iap": C["iap"]["no"], "obj": a["obj"], "ref": a["ref"], "text": text, "basis": basis, "status": "Proposed",
                 "note": "", "auto": text}
            dec.append(d); byid[did] = d
        else:
            d["basis"] = basis
            if d.get("status") == "Lapsed":
                d["status"] = "Proposed"
            # keep the team's own wording; only refresh text the run wrote itself
            if d.get("text") == d.get("auto") and d.get("status") == "Proposed":
                d["text"] = text
            d["auto"] = text
    for d in dec:
        if re.match(r"D\d*-", d["id"]) and d["id"] not in live and d.get("status") == "Proposed":
            d["status"] = "Lapsed"
    # tiles
    req = [r for r in D["req"] if r.get("rstat") == "Open"]
    lat = D["cart"]["sum"].get("latest") or D["cart"]["sum"]
    sea = sum((r.get("L") or 0) for r in D["cart"]["mar"]["rows"])
    C["tiles"] = {
        "open": len(req), "logged": len(D["req"]),
        "delivered": sum(r.get("rstat") == "Delivered (reported)" for r in D["req"]),
        "noqty": sum(r.get("qn") is None for r in req),
        "waf": lat.get("total"), "waf_to": lat.get("last"), "sea": sea, "sea_to": D["cart"]["mar"].get("asof"),
        "acts": len(acts), "done": sum(a["status"] == "Done" for a in acts), "overdue": sum(a["od"] for a in acts),
        "pend": sum(a["status"] == "Pending decision" for a in acts),
    }
    C["today"] = today
    C["asof"] = asof
    save(t, s, e, D)
    print(json.dumps({"objectives": [[o["no"], o["auto"], o.get("manual") or "", o["rating"], o["basis"]] for o in C["objs"]],
                      "proposed": [d["id"] for d in dec if d["status"] == "Proposed"],
                      "lapsed": [d["id"] for d in dec if d["status"] == "Lapsed"],
                      "tiles": C["tiles"]}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--today", required=True, help="Fiji date YYYY-MM-DD")
    ap.add_argument("--asof", required=True)
    a = ap.parse_args()
    run(a.today, a.asof)
    # Situation update tab (D.situ) is worked out from the same data – refresh it on every run (agreed 7 Dec)
    import subprocess, sys, os
    r = subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "situation.py"),
                        "--asof", a.asof], capture_output=True, text=True)
    print("situation.py:", "ok" if r.returncode == 0 else "FAILED\n" + r.stderr[-2000:], file=sys.stderr)
