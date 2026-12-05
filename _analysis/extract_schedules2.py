# -*- coding: utf-8 -*-
"""Robust schedule extractor v2: finds 'Распорядок' independently per pavilion,
handles shifted headers, extra info rows. Read-only. Writes compact JSON."""
import json, os, re, glob
import openpyxl

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")

def extract(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    for cand in wb.worksheets:
        if "вызывн" in cand.title.lower():
            ws = cand
            break
    if ws is None:
        ws = wb.worksheets[0]
    res = {"file": os.path.basename(path), "sheet": ws.title,
           "date_cell": None, "pav1_label": None, "pav2_label": None,
           "pav1_desc": None, "pav2_desc": None,
           "pav1": {"vyhod": None, "motor": None, "stop": None, "extra": [], "rasp": []},
           "pav2": {"vyhod": None, "motor": None, "stop": None, "extra": [], "rasp": []}}

    # scan whole sheet for anchors
    anchors = {"rasp1": None, "rasp2": None, "pav1": None, "pav2": None}
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 80)):
        for cell in row:
            v = cell.value
            if v is None:
                continue
            s = str(v).strip()
            if not s:
                continue
            if re.match(r"^\d{1,2}\s+(октября|сентября|ноября|августа)", s, re.I):
                if res["date_cell"] is None:
                    res["date_cell"] = {"coord": cell.coordinate, "text": s}
            su = s.upper()
            if re.search(r"1\s*ПАВИЛЬОН", su):
                anchors["pav1"] = cell.row
                res["pav1_label"] = s
            if re.search(r"2\s*ПАВИЛЬОН", su):
                anchors["pav2"] = cell.row
                res["pav2_label"] = s
            if "РАСПОРЯДОК" in su:
                if cell.column <= 11:
                    anchors["rasp1"] = cell.row
                else:
                    anchors["rasp2"] = cell.row

    # descriptions: row after pavilion label, col B / col L
    if anchors["pav1"]:
        for r in range(anchors["pav1"] + 1, anchors["pav1"] + 4):
            v = ws.cell(row=r, column=2).value
            if v and str(v).strip() and "ПАВИЛЬОН" not in str(v).upper() and "Распорядок" not in str(v):
                res["pav1_desc"] = str(v).strip()
                break
    if anchors["pav2"]:
        for r in range(anchors["pav2"] + 1, anchors["pav2"] + 4):
            v = ws.cell(row=r, column=12).value
            if v and str(v).strip() and "ПАВИЛЬОН" not in str(v).upper() and "Распорядок" not in str(v):
                res["pav2_desc"] = str(v).strip()
                break

    # header fields: Выход техники / Мотор / Стоп мотор near top (before rasp)
    limit = min(ws.max_row, 80)
    for row in ws.iter_rows(min_row=1, max_row=limit):
        for cell in row:
            v = cell.value
            if v is None:
                continue
            s = str(v).strip()
            sl = s.lower()
            side = "pav1" if cell.column <= 11 else "pav2"
            times = []
            for c2 in range(cell.column + 1, min(cell.column + 22, ws.max_column + 1)):
                v2 = ws.cell(row=cell.row, column=c2).value
                if v2 is not None and str(v2).strip():
                    times.append(str(v2).strip())
            if sl.startswith("выход техники"):
                res[side]["vyhod"] = times
            elif sl == "мотор" or sl.startswith("мотор"):
                if "стоп" not in sl:
                    res[side]["motor"] = times
            elif sl.startswith("стоп мотор"):
                res[side]["stop"] = times
            elif sl.startswith("начало тракта"):
                res[side]["extra"].append({"text": s, "times": times})
            elif sl.startswith("конец тракта"):
                res[side]["extra"].append({"text": s, "times": times})

    # schedule lines below each rasp anchor
    for side, anchor, col, resp_col in (("pav1", anchors["rasp1"], 2, 11), ("pav2", anchors["rasp2"], 12, 21)):
        if not anchor:
            continue
        r = anchor + 1
        # skip the "Что происходит"/"Ответственный" header row if present
        v = ws.cell(row=r, column=col).value
        if v and "происходит" in str(v):
            r += 1
        empty_streak = 0
        while r <= ws.max_row:
            b = ws.cell(row=r, column=col).value
            resp = ws.cell(row=r, column=resp_col).value
            b_s = str(b).strip() if b is not None else ""
            resp_s = str(resp).strip() if resp is not None else ""
            if not b_s:
                empty_streak += 1
                if empty_streak >= 4:
                    break
                r += 1
                continue
            empty_streak = 0
            res[side]["rasp"].append({"row": r, "text": b_s, "resp": resp_s})
            r += 1
    wb.close()
    return res

if __name__ == "__main__":
    files = sorted(glob.glob(os.path.join(BASE, "*.xlsx")))
    files = [f for f in files if "Вызывные листы окт" not in os.path.basename(f)]
    all_data = []
    for f in files:
        try:
            all_data.append(extract(f))
        except Exception as e:
            all_data.append({"file": os.path.basename(f), "error": repr(e)})
    with open(os.path.join(OUT, "all_schedules.json"), "w", encoding="utf-8") as fh:
        json.dump(all_data, fh, ensure_ascii=False, indent=1)
    print("files:", len(all_data))
    for d in all_data:
        if "error" in d:
            print("ERROR", d["file"], d["error"])
        else:
            print(f"{d['file'][:55]:57s} date={str(d['date_cell'])[:40]:42s} "
                  f"p1desc={str(d['pav1_desc'])[:30]:32s} p2rasp={len(d['pav2']['rasp']):3d} "
                  f"p1rasp={len(d['pav1']['rasp']):3d}")