# -*- coding: utf-8 -*-
"""Dump structure of xlsx files to JSON for analysis. Read-only."""
import json, sys, glob, os
import openpyxl

OUT = r"D:\Projects_LLM\rabota\vedomost-web\_analysis"

def dump_sheet(ws, max_rows=200, max_cols=40, formulas=True):
    rows = []
    for r in range(1, min(ws.max_row, max_rows) + 1):
        row = {}
        for c in range(1, min(ws.max_column, max_cols) + 1):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if v is None:
                continue
            if formulas and cell.data_type == 'f':
                v = f"=FORMULA:{v}"
            row[cell.coordinate] = str(v)
        if row:
            rows.append({"row": r, "cells": row})
    return rows

def dump(path, max_rows=200, max_cols=40):
    wb = openpyxl.load_workbook(path, data_only=False)
    out = {"file": os.path.basename(path), "sheets": []}
    for ws in wb.worksheets:
        out["sheets"].append({
            "name": ws.title,
            "dims": ws.dimensions,
            "max_row": ws.max_row,
            "max_col": ws.max_column,
            "merged": [str(m) for m in ws.merged_cells.ranges][:100],
            "rows": dump_sheet(ws, max_rows, max_cols),
        })
    wb.close()
    return out

if __name__ == "__main__":
    target = dump(r"D:\Projects_LLM\rabota\vedomost-web\Вызывные листы окт.xlsx", max_rows=300, max_cols=40)
    with open(os.path.join(OUT, "target_report.json"), "w", encoding="utf-8") as f:
        json.dump(target, f, ensure_ascii=False, indent=1)
    print("target done, sheets:", [s["name"] for s in target["sheets"]])

    # dump 3 sample call sheets with different naming patterns
    samples = [
        r"D:\Projects_LLM\rabota\vedomost-web\В Л  01 10 2026_Пав1_съемка_ОЭ МТ ОЭ _Пав2 съемка Фетисов.xlsx",
        r"D:\Projects_LLM\rabota\vedomost-web\В.Л. 07.10.2026 Пав №1 ОЭ, Мт, ОЭ, СУ; Пав № 2. съемка Секр. Мат., перест.xlsx",
        r"D:\Projects_LLM\rabota\vedomost-web\В.Л. 15.10.2026 Пав. №1 ут. От. эф., Меж. тем, веч. От. эф.; Пав. №2 съемка Фетисов;xlsx.xlsx",
    ]
    for i, s in enumerate(samples):
        d = dump(s, max_rows=300, max_cols=40)
        with open(os.path.join(OUT, f"callsheet_{i}.json"), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
        print(f"callsheet {i} done:", d["file"], [s2["name"] for s2 in d["sheets"]])