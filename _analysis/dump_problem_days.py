# -*- coding: utf-8 -*-
"""Dump pav1/pav2 events for problem days."""
import sys, os, glob
sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
from app.callsheet import parse_callsheet
from app.calc import minutes_to_hm

BASE = r"D:\Projects_LLM\rabota\vedomost-web"

def find_file(day):
    pats = [f"*{day:02d}.10.2026*.xlsx", f"*{day:02d}_10_2026*.xlsx", f"*{day:02d} 10 2026*.xlsx", f"*{day:02d}.10_2026*.xlsx"]
    for p in pats:
        g = [x for x in glob.glob(os.path.join(BASE, p)) if "Вызывные" not in x]
        if g:
            return g[0]
    return None

DAYS = [6, 7, 8, 12, 13, 23, 24, 26, 27, 29, 30]
PAVS = {6: [2], 7: [2], 8: [2], 12: [2], 13: [1, 2], 23: [2], 24: [1], 26: [2], 27: [2], 29: [2], 30: [1]}

for day in DAYS:
    f = find_file(day)
    if not f:
        print(f"!! {day}: файл не найден")
        continue
    cs = parse_callsheet(f)
    print("=" * 80)
    print(f"{day:02d}.10.2026  {os.path.basename(f)[:70]}")
    for pav in PAVS[day]:
        pd = cs.pavilions[pav]
        print(f"  --- pav{pav} desc: {pd.desc}")
        for e in pd.events:
            print(f"   r{e.row:3d} {str(e.start):>5s}-{str(e.end):>5s} [{e.kind:7s}] {str(e.program):25s} | {e.text[:110]}")