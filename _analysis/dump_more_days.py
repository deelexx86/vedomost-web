# -*- coding: utf-8 -*-
import sys, os, glob
sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
from app.callsheet import parse_callsheet

BASE = r"D:\Projects_LLM\rabota\vedomost-web"

def find_file(pat):
    g = [x for x in glob.glob(os.path.join(BASE, pat)) if "Вызывные" not in x]
    return g[0] if g else None

for pat, pavs in [("*23.10.2026*.xlsx", [1]), ("*11.10.2026*.xlsx", [1]),
                  ("*09_10_2026*.xlsx", [2]), ("*18.10_2026*.xlsx", [1]),
                  ("*26.10_2026*.xlsx", [2]), ("*17.10_2026*.xlsx", [2]),
                  ("*16_10_2026*.xlsx", [2])]:
    f = find_file(pat)
    if not f:
        print("!! not found", pat)
        continue
    cs = parse_callsheet(f)
    print("=" * 80)
    print(os.path.basename(f)[:70])
    for pav in pavs:
        pd = cs.pavilions[pav]
        print(f"  pav{pav} desc: {pd.desc} | vyhod: {pd.vyhod} | motor: {pd.motor} | stop: {pd.stop}")
        for e in pd.events:
            print(f"   r{e.row:3d} {str(e.start):>5s}-{str(e.end):>5s} [{e.kind:7s}] {str(e.program):22s} | {e.text[:100]}")