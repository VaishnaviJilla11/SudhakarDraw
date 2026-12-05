#!/usr/bin/env python3
"""Build roster.js from DRAW NAMES.xlsx (final list of 320 dealers)."""
import json
import re

import openpyxl

SRC = "DRAW NAMES.xlsx"

# names typed with a stray prefix in the sheet
NAME_FIX = {"son(ARAVETI HARI KUMAR": "ARAVETI HARI KUMAR"}


def clean(v):
    s = str(v) if v is not None else ""
    return re.sub(r"\s+", " ", s.replace("\u00a0", " ")).strip()


wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb.active

roster = []
for r in ws.iter_rows(min_row=2, values_only=True):
    sn, dealer, name, city = (clean(x) for x in r[:4])
    if not (sn and dealer and name):
        continue
    name = NAME_FIX.get(name, name)
    roster.append({
        "n": len(roster) + 1,
        "group": "DEALER",
        "sno": int(float(sn)),
        "dealer": dealer,
        "name": name,
        "village": city,
    })

# ---------------- checks ----------------
print("people:", len(roster))
print("blank fields:", [x for x in roster if not (x["dealer"] and x["name"] and x["village"])])
sns = sorted(x["sno"] for x in roster)
print("s.no:", sns[0], "to", sns[-1], "unique:", len(set(sns)))

with open("roster.js", "w", encoding="utf-8") as f:
    f.write("/* Room allotment list — %d people.\n" % len(roster))
    f.write("   Generated from DRAW NAMES.xlsx by build-roster.py. */\n")
    f.write("window.ROSTER = ")
    json.dump(roster, f, ensure_ascii=False, indent=0, separators=(",", ":"))
    f.write(";\n")
json.dump(roster, open("roster.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("wrote roster.js")
