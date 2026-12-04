#!/usr/bin/env python3
"""Build roster.js from ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx.

The two sheets list NAME and VILLAGE in opposite column orders, so the mapping
comes from each sheet's own header row. A few SITARA rows were typed in the
other order as well; those are swapped back below.

VITARA is a wealth tier that may overlap with TARA/SITARA: a dealer in VITARA
is tagged on their existing roster entry (no duplicate row). VITARA-only dealers
that are not already present get appended as new entries.
"""
import json
import re

import openpyxl

SRC = "ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx"

# rows whose NAME and VILLAGE cells were typed the other way round
SWAPPED = {"SITARA": {"97", "98", "99", "100", "101"}}

# names that were typed with a stray prefix in the sheet and must read plainly
NAME_FIX = {"son(ARAVETI HARI KUMAR": "ARAVETI HARI KUMAR"}

# dealers that also belong to the VITARA tier (dealer, name) - may overlap
VITARA = {("K.V.P TRADING COMPANY", "PRASAD JILLA"),
          ("K.V.P TRADING COMPANY", "VISHNU JILLA")}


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

# collect vitara members from a VITARA sheet if present, plus the manual set
vitara_keys = set(VITARA)
vitara_rows = []  # full rows for vitara-only dealers not already present
for shname in wb.sheetnames:
    if "VITARA" in shname.upper():
        for r in rows(wb[shname]):
            vitara_keys.add((r["dealer"].upper(), r["name"].upper()))
            vitara_rows.append(r)

# build base roster from TARA / SITARA sheets
sheets = [(n, n.upper().startswith("TARA")) for n in wb.sheetnames
          if "VITARA" not in n.upper()]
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
            "vitara": (r["dealer"].upper(), nm.upper()) in vitara_keys,
        })

# append vitara-only dealers not already present
existing = {(x["dealer"].upper(), x["name"].upper()) for x in roster}
for r in vitara_rows:
    nm = NAME_FIX.get(r["name"], r["name"])
    if (r["dealer"].upper(), nm.upper()) in existing:
        continue
    roster.append({
        "n": len(roster) + 1,
        "group": "VITARA",
        "sno": int(float(r["sn"])) if r["sn"] else len(roster) + 1,
        "dealer": r["dealer"],
        "name": nm,
        "village": r["village"],
        "vitara": True,
    })
    existing.add((r["dealer"].upper(), nm.upper()))

# also tag manual vitara keys that matched nothing? they are already tagged above
# if a manual key was not in base roster and no sheet row, add a stub entry
for (dk, nk) in vitara_keys:
    if (dk, nk) in existing:
        continue
    # find any roster? no; append minimal
    roster.append({
        "n": len(roster) + 1,
        "group": "VITARA",
        "sno": len(roster) + 1,
        "dealer": dk.title(),
        "name": nk.title(),
        "village": "",
        "vitara": True,
    })
    existing.add((dk, nk))

# ensure every entry has vitara flag
for x in roster:
    x.setdefault("vitara", False)

# ---------------- checks ----------------
print("people:", len(roster))
print("per group:", {g: sum(1 for x in roster if x["group"] == g) for g in ("TARA", "SITARA", "VITARA")})
print("vitara count:", sum(1 for x in roster if x["vitara"]))
print("vitara names:", [x["name"] for x in roster if x["vitara"]])
print("blank fields:", [x for x in roster if not (x["dealer"] and x["name"])])
for g in ("TARA", "SITARA"):
    sns = sorted(x["sno"] for x in roster if x["group"] == g)
    if sns:
        print(g, "rows", len(sns), "s.no", sns[0], "to", sns[-1])

with open("roster.js", "w", encoding="utf-8") as f:
    f.write("/* Room allotment list, TARA + SITARA (+ VITARA tier) — %d people.\n" % len(roster))
    f.write("   Generated from ROOM ALLOTMENT LIST FINAL REVISIED-2.xlsx by build-roster.py. */\n")
    f.write("window.ROSTER = ")
    json.dump(roster, f, ensure_ascii=False, indent=0, separators=(",", ":"))
    f.write(";\n")
json.dump(roster, open("roster.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("wrote roster.js")
