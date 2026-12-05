# -*- coding: utf-8 -*-
import sys, os, glob
sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
from app.callsheet import parse_callsheet

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
for pat in ["*15.10.2026*.xlsx", "*20.10.2026*.xlsx"]:
    f = [x for x in glob.glob(os.path.join(BASE, pat)) if "Вызывные" not in x][0]
    cs = parse_callsheet(f)
    print("=" * 80)
    print(os.path.basename(f)[:70])
    pd = cs.pavilions[2]
    print(f"  pav2 desc: {pd.desc} | vyhod: {pd.vyhod} | motor: {pd.motor} | stop: {pd.stop}")
    for e in pd.events:
        print(f"   r{e.row:3d} {str(e.start):>5s}-{str(e.end):>5s} [{e.kind:7s}] {str(e.program):22s} | {e.text[:100]}")