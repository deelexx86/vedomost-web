# -*- coding: utf-8 -*-
"""Inspect problem files: dump all non-empty cells of first sheet, rows 1-120, cols A-W."""
import json, os, glob
import openpyxl

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")

def inspect(path, tag):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    res = {"tag": tag, "file": os.path.basename(path), "sheet": ws.title,
           "max_row": ws.max_row, "max_col": ws.max_column, "cells": []}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 130), max_col=min(ws.max_column, 23)):
        for cell in row:
            v = cell.value
            if v is None:
                continue
            s = str(v).strip()
            if s:
                res["cells"].append({"c": cell.coordinate, "v": s[:300]})
    wb.close()
    with open(os.path.join(OUT, f"inspect_{tag}.json"), "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    print(tag, "done, cells:", len(res["cells"]))

if __name__ == "__main__":
    targets = {
        "oct02": glob.glob(os.path.join(BASE, "*02.10.2026*.xlsx"))[0],
        "oct08": glob.glob(os.path.join(BASE, "*08.10.2026*.xlsx"))[0],
        "oct09": glob.glob(os.path.join(BASE, "*09_10_2026*.xlsx"))[0],
        "oct16": glob.glob(os.path.join(BASE, "*16_10_2026*.xlsx"))[0],
        "oct17": glob.glob(os.path.join(BASE, "*17.10_2026*.xlsx"))[0],
        "oct23": glob.glob(os.path.join(BASE, "*23.10.2026*.xlsx"))[0],
        "oct24": glob.glob(os.path.join(BASE, "*24.10_2026*.xlsx"))[0],
        "oct30": glob.glob(os.path.join(BASE, "*30.10.2026*.xlsx"))[0],
    }
    for tag, p in targets.items():
        inspect(p, tag)