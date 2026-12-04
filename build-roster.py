#!/usr/bin/env python3
"""Build roster.js from ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx.

The two sheets list NAME and VILLAGE in opposite column orders, so the mapping
comes from each sheet's own header row. A few SITARA rows were typed in the
other order as well; those are swapped back below.
"""
import json
import re

import openpyxl

SRC = "ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx"

# rows whose NAME and VILLAGE cells were typed the other way round
SWAPPED = {"SITARA": {"97", "98", "99", "100", "101"}}

# names that were typed with a stray prefix in the sheet and must read plainly
NAME_FIX = {"son(ARAVETI HARI KUMAR": "ARAVETI HARI KUMAR"}


def clean(v):
    s = str(v) if v is not None else ""
    return re.sub(r"\s+", " ", s.replace("\u00a0", " ")).strip()


def column_map(ws):
    header = [clean(c).upper() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    out = {}
    for i, h in enumerate(header):
        if h.startswith("S.NO") or h.startswith("S.N0"):
            out["sn"] = i
        elif h.startswith("CODE"):
            out["code"] = i
        elif h.startswith("BRANCH"):
            out["branch"] = i
        elif "DEALER" in h:
            out["dealer"] = i
        elif h == "VILLAGE":
            out["village"] = i
        elif h == "NAME":
            out["name"] = i
        elif h.startswith("PH"):
            out["phone"] = i
        elif h.startswith("ROOM"):
            out["room"] = i
    return out


def rows(ws):
    cols = column_map(ws)
    for r in ws.iter_rows(min_row=2, values_only=True):
        get = lambda k: clean(r[cols[k]]) if k in cols and cols[k] < len(r) else ""
        if not get("dealer") or not get("sn"):
            continue  # blank spacer row or an unnumbered stray line
        yield {k: get(k) for k in ("sn", "code", "branch", "dealer", "name", "village", "phone", "room")}


wb = openpyxl.load_workbook(SRC, data_only=True)
sheets = [(n, n.upper().startswith("TARA")) for n in wb.sheetnames]
sheets.sort(key=lambda s: (0 if s[1] else 1, s[0]))

roster = []
for name, is_tara in sheets:
    for r in rows(wb[name]):
        group = "TARA" if is_tara else "SITARA"
        nm, vl = r["name"], r["village"]
        if r["sn"] in SWAPPED.get(group, set()):
            nm, vl = vl, nm
        nm = NAME_FIX.get(nm, nm)
        roster.append({
            "n": len(roster) + 1,
            "group": group,
            "sno": int(float(r["sn"])),
            "dealer": r["dealer"],
            "name": nm,
            "village": vl,
        })

# ---------------- checks ----------------
print("people:", len(roster))
print("per group:", {g: sum(1 for x in roster if x["group"] == g) for g in ("TARA", "SITARA")})
print("blank fields:", [x for x in roster if not (x["dealer"] and x["name"] and x["village"])])

villages = {x["village"].upper() for x in roster}
print("a name that is also a village:", [x["n"] for x in roster if x["name"].upper() in villages])

seen = {}
for x in roster:
    seen.setdefault((x["group"], x["dealer"].upper(), x["name"].upper()), []).append(x["n"])
print("duplicate person rows:", {k: v for k, v in seen.items() if len(v) > 1})

for g in ("TARA", "SITARA"):
    sns = sorted(x["sno"] for x in roster if x["group"] == g)
    print(g, "rows", len(sns), "s.no", sns[0], "to", sns[-1],
          "missing", [i for i in range(1, sns[-1] + 1) if i not in set(sns)])

with open("roster.js", "w", encoding="utf-8") as f:
    f.write("/* Room allotment list, TARA + SITARA sheets — %d people.\n" % len(roster))
    f.write("   Generated from ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx by build-roster.py. */\n")
    f.write("window.ROSTER = ")
    json.dump(roster, f, ensure_ascii=False, indent=0, separators=(",", ":"))
    f.write(";\n")
json.dump(roster, open("roster.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("wrote roster.js")
