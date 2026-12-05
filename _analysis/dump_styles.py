# -*- coding: utf-8 -*-
"""Dump styles/number formats/widths of target report. Read-only."""
import json, os
import openpyxl

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")

wb = openpyxl.load_workbook(os.path.join(BASE, "Вызывные листы окт.xlsx"))
res = {}
for ws in wb.worksheets:
    s = {"cols": {}, "rows": {}, "cells": {}}
    for col, dim in ws.column_dimensions.items():
        s["cols"][col] = {"width": dim.width, "hidden": dim.hidden}
    for r, dim in ws.row_dimensions.items():
        s["rows"][str(r)] = {"height": dim.height}
    for coord in ["A1", "B1", "C1", "AG1", "A2", "B2", "A3", "B3", "E3", "AG3",
                  "A8", "B8", "AG8", "A9", "B9", "A10", "B10", "A11", "B11", "AG11"]:
        c = ws[coord]
        s["cells"][coord] = {
            "value": str(c.value)[:60] if c.value is not None else None,
            "number_format": c.number_format,
            "font": {"name": c.font.name, "size": c.font.size, "bold": c.font.bold, "italic": c.font.italic},
            "alignment": {"h": c.alignment.horizontal, "v": c.alignment.vertical, "wrap": c.alignment.wrap_text},
            "fill": (str(c.fill.fgColor.rgb) if c.fill and c.fill.fill_type else None),
            "border": {side: (getattr(c.border, side).style if getattr(c.border, side) else None)
                       for side in ("left", "right", "top", "bottom")},
        }
    res[ws.title] = s
wb.close()
with open(os.path.join(OUT, "target_styles.json"), "w", encoding="utf-8") as f:
    json.dump(res, f, ensure_ascii=False, indent=1)
print("done")