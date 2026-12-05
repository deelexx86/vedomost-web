# -*- coding: utf-8 -*-
"""Extract schedule rows (pavilion1 col B, pavilion2 col L) + headers from all call sheets.
Read-only. Writes compact JSON."""
import json, os, re, glob
import openpyxl

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")

def col_letter_to_idx(s):
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n

def extract(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    ws = None
    for cand in wb.worksheets:
        if "вызывн" in cand.title.lower():
            ws = cand
            break
    if ws is None:
        ws = wb.worksheets[0]
    res = {"file": os.path.basename(path), "sheet": ws.title, "header": {}, "pav1": [], "pav2": []}
    # find key rows
    date_val = None
    pav1_header_row = pav2_header_row = None
    rasp_row = None
    motor = stop = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 60)):
        for cell in row:
            v = cell.value
            if v is None:
                continue
            s = str(v).strip()
            if not s:
                continue
            if re.match(r"^\d{2}\s+(октября|сентября|ноября)", s, re.I) and date_val is None:
                date_val = s
            if "1 ПАВИЛЬОН" in s.upper():
                pav1_header_row = cell.row
                res["header"]["pav1_label"] = s
                # description usually in same row+1 near col B
            if "2 ПАВИЛЬОН" in s.upper():
                pav2_header_row = cell.row
                res["header"]["pav2_label"] = s
            if "Распорядок" in s:
                rasp_row = cell.row
            if s.lower().startswith("выход техники"):
                # time may be in nearby cells of same row
                times = []
                for c2 in range(cell.column + 1, min(cell.column + 20, ws.max_column + 1)):
                    v2 = ws.cell(row=cell.row, column=c2).value
                    if v2 is not None and str(v2).strip():
                        times.append((ws.cell(row=cell.row, column=c2).coordinate, str(v2).strip()))
                res["header"].setdefault("vyhod", []).append({"row": cell.row, "col": cell.column_letter, "times": times})
            if s.lower() == "мотор":
                times = []
                for c2 in range(cell.column + 1, min(cell.column + 20, ws.max_column + 1)):
                    v2 = ws.cell(row=cell.row, column=c2).value
                    if v2 is not None and str(v2).strip():
                        times.append((ws.cell(row=cell.row, column=c2).coordinate, str(v2).strip()))
                res["header"].setdefault("motor", []).append({"row": cell.row, "col": cell.column_letter, "times": times})
            if s.lower().startswith("стоп мотор"):
                times = []
                for c2 in range(cell.column + 1, min(cell.column + 20, ws.max_column + 1)):
                    v2 = ws.cell(row=cell.row, column=c2).value
                    if v2 is not None and str(v2).strip():
                        times.append((ws.cell(row=cell.row, column=c2).coordinate, str(v2).strip()))
                res["header"].setdefault("stop", []).append({"row": cell.row, "col": cell.column_letter, "times": times})
    res["header"]["date"] = date_val
    res["header"]["pav1_row"] = pav1_header_row
    res["header"]["pav2_row"] = pav2_header_row
    res["header"]["rasp_row"] = rasp_row

    # collect schedule lines: below rasp_row, col B..K (pav1) and L..U (pav2)
    if rasp_row:
        r = rasp_row + 2  # skip header row "Что происходит"/"Ответственный"
        while r <= ws.max_row:
            b = ws.cell(row=r, column=2).value
            l = ws.cell(row=r, column=12).value
            b_s = str(b).strip() if b is not None else ""
            l_s = str(l).strip() if l is not None else ""
            if not b_s and not l_s:
                # allow one empty row gap? stop after 2 consecutive empties
                r += 1
                if r > rasp_row + 2 and not any(
                    ws.cell(row=rr, column=cc).value
                    for rr in range(r, min(r + 3, ws.max_row + 1))
                    for cc in (2, 12)
                ):
                    break
                continue
            if b_s:
                res["pav1"].append({"row": r, "text": b_s})
            if l_s:
                res["pav2"].append({"row": r, "text": l_s})
            r += 1
            if r > ws.max_row:
                break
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
            all_data.append({"file": os.path.basename(f), "error": str(e)})
    with open(os.path.join(OUT, "all_schedules.json"), "w", encoding="utf-8") as fh:
        json.dump(all_data, fh, ensure_ascii=False, indent=1)
    print("files:", len(all_data))
    for d in all_data:
        if "error" in d:
            print("ERROR", d["file"], d["error"])
        else:
            print(d["file"][:60], "| pav1:", len(d["pav1"]), "pav2:", len(d["pav2"]), "| date:", d["header"].get("date"))