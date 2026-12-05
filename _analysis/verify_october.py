# -*- coding: utf-8 -*-
"""
Полная сверка: расчёт по всем 28 вызывным листам vs целевой отчёт
"Вызывные листы окт.xlsx" — по всем ячейкам минут и строк "смена".
Read-only. Вывод: _analysis/verification_report.txt + verification_report.json
"""
import json, os, re, sys, glob, calendar

sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
import openpyxl
from app.callsheet import parse_callsheet
from app.calc import compute_callsheet, minutes_to_hm

BASE = r"D:\Projects_LLM\rabota\vedomost-web"
OUT = os.path.join(BASE, "_analysis")
TARGET = os.path.join(BASE, "Вызывные листы окт.xlsx")

def col_to_idx(s):
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n

def eval_formula(f):
    """Безопасно вычислить простую арифметику из формулы отчёта."""
    if not isinstance(f, str) or not f.startswith("="):
        return None
    expr = f[1:]
    if not re.fullmatch(r"[\d+\-*/(). ]+", expr):
        return None  # SUM и прочие — пропускаем
    try:
        return eval(expr, {"__builtins__": {}}, {})
    except Exception:
        return None

def load_target():
    """Возвращает {sheet: {row_label: {day: minutes}}} и {sheet: {day: shift}} из целевого отчёта."""
    # сначала пробуем кэшированные значения
    wb_v = openpyxl.load_workbook(TARGET, data_only=True)
    wb_f = openpyxl.load_workbook(TARGET, data_only=False)
    result = {}
    for ws_v, ws_f in zip(wb_v.worksheets, wb_f.worksheets):
        sheet = {"rows": {}, "shift": {}, "shifts_rounded": {}}
        # заголовки дней
        day_cols = {}
        for c in range(2, 33):  # B..AF
            v = ws_v.cell(row=1, column=c).value
            if hasattr(v, "day"):
                day_cols[v.day] = c
        # строки категорий/передач
        for r in range(3, ws_v.max_row + 1):
            label = ws_v.cell(row=r, column=1).value
            if label is None:
                continue
            label = str(label).strip()
            if label in ("Дата", "Наим", "Всего", "Продолжительность смены", "Количество смен"):
                if label == "Продолжительность смены":
                    for day, c in day_cols.items():
                        val = ws_v.cell(row=r, column=c).value
                        if val is None:
                            val = eval_formula(ws_f.cell(row=r, column=c).value)
                        if val is not None:
                            sheet["shift"][day] = int(val)
                continue
            row_vals = {}
            for day, c in day_cols.items():
                val = ws_v.cell(row=r, column=c).value
                if val is None:
                    val = eval_formula(ws_f.cell(row=r, column=c).value)
                if val is None:
                    continue
                if isinstance(val, str):
                    # ручные значения типа "20", "1.2"
                    try:
                        val = float(val)
                    except ValueError:
                        val = None
                if val is not None:
                    row_vals[day] = int(val) if float(val).is_integer() else float(val)
            # строка 11/19 — округлённые смены (строки с label "Количество смен" вторая)
            if label == "Количество смен" and r > 10:
                sheet["shifts_rounded"] = {day: row_vals.get(day) for day in day_cols if day in row_vals}
                continue
            if any(v is not None for v in row_vals.values()):
                sheet["rows"][label] = row_vals
        result[ws_v.title] = sheet
    wb_v.close(); wb_f.close()
    return result

def main():
    target = load_target()
    print("Целевые листы:", list(target.keys()))
    for name, sh in target.items():
        print(f"  {name}: строки {list(sh['rows'].keys())}")

    files = sorted(glob.glob(os.path.join(BASE, "*.xlsx")))
    files = [f for f in files if "Вызывные листы окт" not in os.path.basename(f)]

    diffs = []
    matches = 0
    day_results = {}
    for f in files:
        cs = parse_callsheet(f)
        if cs.doc_date is None or cs.doc_date.month != 10 or cs.doc_date.year != 2026:
            print(f"!! {os.path.basename(f)}: дата не определена/не октябрь: {cs.doc_date}")
            continue
        day = cs.doc_date.day
        results = compute_callsheet(cs)
        day_results[day] = {}
        for pav, key in ((1, "АСБ-1 окт"), (2, "АСБ-2 окт")):
            r = results.get(pav)
            if r is None:
                continue
            day_results[day][pav] = r.to_dict()
            sh = target.get(key)
            if not sh:
                continue
            # сверка строк
            expected_rows = sh["rows"]
            computed_rows = dict(r.row_minutes)
            all_labels = set(expected_rows) | set(computed_rows)
            for label in all_labels:
                exp = expected_rows.get(label, {}).get(day, 0)
                got = computed_rows.get(label, 0)
                if exp == got:
                    matches += 1
                else:
                    diffs.append({"file": cs.source_file, "day": day, "sheet": key,
                                  "row": label, "computed": got, "target": exp,
                                  "blocks": [(b.program, minutes_to_hm(b.start), minutes_to_hm(b.end), b.minutes) for b in r.blocks]})
            # сверка смены
            exp_shift = sh["shift"].get(day)
            got_shift = r.shift_minutes
            if exp_shift is None and got_shift is None:
                matches += 1
            elif exp_shift is None or got_shift is None or exp_shift != got_shift:
                diffs.append({"file": cs.source_file, "day": day, "sheet": key,
                              "row": "Продолжительность смены", "computed": got_shift, "target": exp_shift,
                              "blocks": []})
        # предупреждения парсинга
        for w in cs.warnings:
            diffs.append({"file": cs.source_file, "day": day, "sheet": "-", "row": "WARNING",
                          "computed": w, "target": None, "blocks": []})
        for pav, r in results.items():
            for w in r.warnings:
                diffs.append({"file": cs.source_file, "day": day, "sheet": f"pav{pav}", "row": "WARNING",
                              "computed": w, "target": None, "blocks": []})

    print()
    print(f"Совпало ячеек: {matches}, расхождений: {len([d for d in diffs if d['row'] not in ('WARNING',)])}")
    print()
    print("=== РАСХОЖДЕНИЯ ===")
    for d in diffs:
        if d["row"] == "WARNING":
            continue
        print(f"  {d['day']:02d}.10 [{d['sheet']}] {d['row']}: расчёт={d['computed']} отчёт={d['target']}")
        for b in d["blocks"]:
            print(f"      блок {b[0]} {b[1]}-{b[2]} = {b[3]}")
    print()
    print("=== ПРЕДУПРЕЖДЕНИЯ ===")
    for d in diffs:
        if d["row"] == "WARNING":
            print(f"  {d.get('day','--')} {d['file'][:45]} [{d['sheet']}]: {d['computed'][:110]}")

    with open(os.path.join(OUT, "verification_report.json"), "w", encoding="utf-8") as fh:
        json.dump({"matches": matches, "diffs": diffs, "day_results": day_results}, fh, ensure_ascii=False, indent=1, default=str)
    print()
    print("Сохранено в _analysis/verification_report.json")

if __name__ == "__main__":
    main()