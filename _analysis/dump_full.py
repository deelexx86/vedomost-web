# -*- coding: utf-8 -*-
"""Re-dump target report fully (formulas AND cached values) + readable schedule dump."""
import json, os, re, glob
import openpyxl

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")

# ---- 1. target report: both sheets, every non-empty cell, formula + value
wb = openpyxl.load_workbook(os.path.join(BASE, "Вызывные листы окт.xlsx"), data_only=False)
wbv = openpyxl.load_workbook(os.path.join(BASE, "Вызывные листы окт.xlsx"), data_only=True)
dump = {}
for ws in wb.worksheets:
    wsv = wbv[ws.title]
    rows = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            v = wsv[c.coordinate].value
            rows.append({"coord": c.coordinate, "formula": str(c.value), "value": repr(v)})
    dump[ws.title] = {"max_row": ws.max_row, "max_col": ws.max_column, "cells": rows}
with open(os.path.join(OUT, "target_full_dump.json"), "w", encoding="utf-8") as fh:
    json.dump(dump, fh, ensure_ascii=False, indent=1)

# ---- 2. readable schedule dump
data = json.load(open(os.path.join(OUT, "all_schedules.json"), encoding="utf-8"))
lines = []
lines.append("ENTRIES: %d" % len(data))
for e in data:
    lines.append("=" * 100)
    lines.append("FILE: %s" % e["file"])
    lines.append("date_cell: %s | p1desc: %s | p2desc: %s" % (
        e.get("date_cell"), e.get("pav1_desc"), e.get("pav2_desc")))
    for side in ("pav1", "pav2"):
        s = e[side]
        lines.append("-" * 80)
        lines.append("### %s  vyhod=%s motor=%s stop=%s extra=%s" % (
            side, s.get("vyhod"), s.get("motor"), s.get("stop"), s.get("extra")))
        for r in s["rasp"]:
            lines.append("  [%3d] %s   ||resp: %s" % (r["row"], r["text"], r["resp"]))
with open(os.path.join(OUT, "readable_schedules.txt"), "w", encoding="utf-8") as fh:
    fh.write("\n".join(lines))
print("OK lines:", len(lines))
