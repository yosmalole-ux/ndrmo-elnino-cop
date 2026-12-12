#!/usr/bin/env python3
"""Read the team's IAP action tracker (Google Sheet "IAP #18", kept by hand by the NEOC) into the
Command brief (D.cmd.acts). ONE WAY ONLY: this tool never writes to the sheet, and the run must not
either (agreed with Yos, 12 Dec 2026 – the sheet is updated manually).

The sheet id and range are in tools/im_state.json "iap_sheet". Each run:
  1. get_values on that range (read only) and save the result, e.g. to /tmp/iap.json
  2. python3 tools/iap_sheet.py --values /tmp/iap.json [--dry]
  3. python3 tools/command_brief.py ... (ratings and proposals from the updated actions)

Sheet layout (Annex 1 – Action Tracking Matrix): a header row with Ref | Strategy | Action | Lead |
Due | Status | Updates/Remarks; objective rows ("Objective 1: ...") between the action rows.
"Status" there is New / C/O (new in this IAP or carried over), not progress.

What is taken from the sheet (the sheet wins over the dashboard):
  * Action, Lead (National Disaster Coordinator written NATDISCOORD, as on the COP) and Due (as written) – if the sheet text differs; the due date is worked out again
    from the Due text (latest date in it; none for "Daily").
  * Status New / C/O – kept as "iapst".
  * Updates/Remarks – when a remark is new or changed since the last read, it is added to the action's
    progress as "<date> NEOC note (IAP tracker): <remark>" and the action's "Date updated" is set.
    Remarks already read are remembered in im_state.json so they are not added twice.
  * A Ref in the sheet that is not in the dashboard is added as a new action (status Not started).
What is NOT taken: progress status (Done / In progress / Pending decision) – the sheet has none; the
run keeps working it out from the reports. Dashboard actions missing from the sheet are only reported.

The tool stops (exit 2, nothing changed) if the sheet's header is not as expected or the sheet says it
is for a different IAP than D.cmd.iap.no – then a new IAP sheet needs to go into im_state.json.
"""
import argparse, datetime, json, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from im_sync import read_D, write_D, load_values, STATE

HDR = ["Ref", "Strategy", "Action", "Lead", "Due", "Status", "Updates/Remarks"]
REF = re.compile(r"^\d+\.\d+[a-z]?$")
MON = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
DATE = re.compile(r"(\d{1,2})(?:\s*[–-]\s*\d{1,2})?\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*", re.I)
SRC = "IAP #{n} tracker sheet (NEOC, Updates/Remarks)"


def due_date(text, issued):
    """Latest date in the Due text as YYYY-MM-DD ("" if none). The year follows the IAP issue date."""
    out = []
    for d, m in DATE.findall(text or ""):
        mo = MON[m[:3].lower()]
        y = issued.year + (1 if mo < issued.month - 6 else 0)
        out.append(datetime.date(y, mo, int(d)))
    return max(out).isoformat() if out else ""


def short_of(act):
    s = re.split(r"[:;–]", act, maxsplit=1)[0].strip()
    return s if len(s) <= 60 else s[:57].rstrip() + "…"


def day(today):
    d = datetime.date.fromisoformat(today)
    return f"{d.day} {d.strftime('%b')}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--values", required=True, help="saved get_values result of the IAP sheet")
    ap.add_argument("--today", help="YYYY-MM-DD (default D.cmd.today)")
    ap.add_argument("--dry", action="store_true")
    a = ap.parse_args()

    st = json.load(open(STATE))
    cfg = st["iap_sheet"]
    rows = next(iter(load_values([a.values]).values()))
    D = read_D()
    C = D["cmd"]
    today = a.today or C.get("today") or datetime.date.today().isoformat()
    issued = datetime.datetime.strptime(re.match(r"\d+ \w{3} \d{4}", C["iap"]["issued"]).group(0), "%d %b %Y").date()
    rep = {"changed": [], "remarks": [], "new_actions": [], "not_in_sheet": [], "errors": []}

    # header row and IAP number
    hi = next((i for i, r in enumerate(rows) if [str(x).strip() for x in r[1:8]][:3] == HDR[:3]), None)
    if hi is None or [str(x).strip() for x in rows[hi][1:8]] != HDR:
        rep["errors"].append({"why": "header row not found or columns changed", "expected": HDR,
                              "found": rows[hi][1:8] if hi is not None else None})
    top = " ".join(str(x) for r in rows[:hi or 0] for x in r)
    m = re.search(r"IAP\s*#?\s*(\d+)", top)
    if m and int(m.group(1)) != C["iap"]["no"]:
        rep["errors"].append({"why": f"sheet is for IAP {m.group(1)}, dashboard follows IAP {C['iap']['no']}"})
    if cfg.get("iap") and cfg["iap"] != C["iap"]["no"]:
        rep["errors"].append({"why": f"im_state iap_sheet is for IAP {cfg['iap']}, dashboard follows IAP {C['iap']['no']} – put the new IAP sheet id in im_state.json"})
    if rep["errors"]:
        print(json.dumps(rep, ensure_ascii=False, indent=1))
        return 2

    acts = {x["ref"]: x for x in C["acts"]}
    seen = cfg.setdefault("seen", {})
    src = SRC.format(n=C["iap"]["no"])
    in_sheet = []
    for r in rows[hi + 1:]:
        r = [str(x).strip() for x in r] + [""] * 8
        ref, _strat, act, lead, duew, iapst, rem = r[1:8]
        lead = re.sub(r"National Disaster Coordinator", "NATDISCOORD", lead)  # the COP uses the term NATDISCOORD
        if not REF.match(ref):
            continue
        in_sheet.append(ref)
        x = acts.get(ref)
        if x is None:
            x = {"ref": ref, "obj": int(ref.split(".")[0]), "short": short_of(act), "act": act, "lead": lead,
                 "duew": duew, "due": due_date(duew, issued), "status": "Not started", "prog": "", "gap": "—",
                 "upd": day(today), "src": src}
            C["acts"].append(x)
            acts[ref] = x
            rep["new_actions"].append(ref)
        for f, v in (("act", act), ("lead", lead), ("duew", duew), ("iapst", iapst)):
            if v and (x.get(f) or "").strip() != v:
                rep["changed"].append({"ref": ref, "field": f, "old": x.get(f), "new": v})
                x[f] = v
                if f == "duew":
                    x["due"] = due_date(v, issued)
                    rep["changed"].append({"ref": ref, "field": "due", "new": x["due"]})
        if rem and rem != seen.get(ref):
            note = f"{day(today)} NEOC note (IAP tracker): {rem}"
            x["prog"] = (x["prog"] + " · " if x.get("prog") else "") + note
            x["upd"] = day(today)
            if src not in (x.get("src") or ""):
                x["src"] = (x["src"] + "; " if x.get("src") else "") + src
            rep["remarks"].append({"ref": ref, "remark": rem})
        seen[ref] = rem
    rep["not_in_sheet"] = [k for k in acts if k not in in_sheet]
    order = {k: i for i, k in enumerate(in_sheet)}
    C["acts"].sort(key=lambda x: order.get(x["ref"], 10 ** 6))
    if not a.dry:
        write_D(D)
        json.dump(st, open(STATE, "w"), indent=1, ensure_ascii=False)
    print(json.dumps(rep, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    sys.exit(main())
