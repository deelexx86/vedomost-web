# -*- coding: utf-8 -*-
"""
E2E-тест приложения:
1. Парсит все 28 вызывных листов октября через app.callsheet + app.calc.
2. Складывает в SQLite-хранилище (app.store).
3. Генерирует ведомость xlsx (app.report) во временный файл.
4. Сверяет с целевым "Вызывные листы окт.xlsx" по всем ячейкам значений.

Ожидаемые известные расхождения (ручные корректировки автора отчёта,
выводимые только вручную — см. _analysis/RULES.md §7):
  12.10 pav2: Наши люди 270 (расчёт 315), Трибунал 375 (расчёт 420), смена 645 (расчёт 720)
  23.10 pav2: Здравствуйте товарищи 600 (расчёт 450), Код доступа 60 (расчёт 120),
              смена 660 (расчёт 690), строка "Песня" 240 в отчёте отсутствует
Read-only к оригиналам; пишет только во временные файлы и data/test_e2e.sqlite3.
"""
import io
import os
import re
import sys
import glob
import calendar
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
from app.callsheet import parse_callsheet
from app.calc import compute_callsheet
from app.store import Store
from app.report import build_report_bytes, month_key, collect_month

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TARGET = os.path.join(BASE, "Вызывные листы окт.xlsx")
DB = os.path.join(BASE, "data", "test_e2e.sqlite3")

KNOWN_DIFFS = {
    ("АСБ-2", "Наши люди", 12): (270, 315),
    ("АСБ-2", "Трибунал", 12): (375, 420),
    ("АСБ-2", "__shift__", 12): (645, 720),
    ("АСБ-2", "Здравствуйте, товарищи", 23): (600, 450),
    ("АСБ-2", "Код доступа", 23): (60, 120),
    ("АСБ-2", "__shift__", 23): (660, 690),
    ("АСБ-2", "Песня", 23): (None, 240),
}


def eval_formula(f):
    if not isinstance(f, str) or not f.startswith("="):
        return None
    expr = f[1:]
    if not re.fullmatch(r"[\d+\-*/(). ]+", expr):
        return None
    try:
        return eval(expr, {"__builtins__": {}}, {})
    except Exception:
        return None


def load_target_cells():
    """{sheet: {(row_name, day): value}} — значения целевого отчёта."""
    wb_v = openpyxl.load_workbook(TARGET, data_only=True)
    wb_f = openpyxl.load_workbook(TARGET, data_only=False)
    out = {}
    for ws_v, ws_f in zip(wb_v.worksheets, wb_f.worksheets):
        sheet_key = "АСБ-1" if ws_v.title.startswith("АСБ-1") else "АСБ-2"
        day_cols = {}
        for c in range(2, 33):
            v = ws_v.cell(row=1, column=c).value
            if hasattr(v, "day"):
                day_cols[v.day] = c
        cells = {}
        for r in range(3, ws_v.max_row + 1):
            label = ws_v.cell(row=r, column=1).value
            if label is None:
                continue
            label = str(label).strip()
            if label in ("Дата", "Наим", "Всего"):
                continue
            if label == "Продолжительность смены":
                label = "__shift__"
            if label == "Количество смен":
                continue  # строка 11/19 — ручные округления, сравниваем отдельно
            for day, c in day_cols.items():
                val = ws_v.cell(row=r, column=c).value
                if val is None:
                    val = eval_formula(ws_f.cell(row=r, column=c).value)
                if val is None:
                    continue
                if isinstance(val, str):
                    try:
                        val = float(val)
                    except ValueError:
                        continue
                cells[(label, day)] = int(val) if float(val).is_integer() else val
        out[sheet_key] = cells
    wb_v.close(); wb_f.close()
    return out


def load_generated_cells(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    out = {}
    for ws in wb.worksheets:
        sheet_key = "АСБ-1" if ws.title.startswith("АСБ-1") else "АСБ-2"
        day_cols = {}
        for c in range(2, ws.max_column + 1):
            v = ws.cell(row=1, column=c).value
            if isinstance(v, datetime):
                day_cols[v.day] = c
        cells = {}
        for r in range(3, ws.max_row + 1):
            label = ws.cell(row=r, column=1).value
            if label is None:
                continue
            label = str(label).strip()
            if label in ("Дата", "Наим", "Всего", "Количество смен"):
                continue
            if label == "Продолжительность смены":
                label = "__shift__"
            for day, c in day_cols.items():
                val = ws.cell(row=r, column=c).value
                if val is None:
                    val = eval_formula(ws.cell(row=r, column=c).value)
                if val is None:
                    continue
                cells[(label, day)] = val
        out[sheet_key] = cells
    wb.close()
    return out


def main():
    # 1-2. парсим и складываем
    if os.path.exists(DB):
        os.remove(DB)
    store = Store(DB)
    files = sorted(glob.glob(os.path.join(BASE, "*.xlsx")))
    files = [f for f in files if "Вызывные листы окт" not in os.path.basename(f)]
    n_ok = 0
    for f in files:
        cs = parse_callsheet(f)
        assert cs.doc_date is not None, f"нет даты: {f}"
        res = compute_callsheet(cs)
        month = month_key(cs.doc_date)
        for pav, r in res.items():
            pd = cs.pavilions.get(pav)
            store.upsert_day(month, cs.doc_date.isoformat(), pav, os.path.basename(f),
                             pd.desc if pd else None, r.to_dict(),
                             [e.to_dict() for e in (pd.events if pd else [])])
        n_ok += 1
    print(f"Обработано файлов: {n_ok}")
    assert n_ok == 28, f"ожидалось 28 файлов, обработано {n_ok}"

    # 3. генерируем ведомость
    data = build_report_bytes(store, "2026-10")
    gen_path = os.path.join(BASE, "data", "generated_october.xlsx")
    with open(gen_path, "wb") as fh:
        fh.write(data)
    print(f"Сгенерировано: {gen_path} ({len(data)} байт)")

    # 4. сверяем
    target = load_target_cells()
    generated = load_generated_cells(gen_path)
    matches = 0
    diffs = []
    for sheet in ("АСБ-1", "АСБ-2"):
        tcells = target.get(sheet, {})
        gcells = generated.get(sheet, {})
        all_keys = set(tcells) | set(gcells)
        for key in sorted(all_keys):
            tv = tcells.get(key)
            gv = gcells.get(key)
            if tv == gv:
                matches += 1
            else:
                known = KNOWN_DIFFS.get((sheet, key[0], key[1]))
                diffs.append((sheet, key[0], key[1], tv, gv, known is not None))
    unexpected = [d for d in diffs if not d[5]]
    print(f"\nСовпало ячеек: {matches}")
    print(f"Всего расхождений: {len(diffs)} (ожидаемых/известных: {len(diffs) - len(unexpected)})")
    print("\n--- Расхождения ---")
    for d in diffs:
        mark = "KNOWN" if d[5] else "UNEXPECTED"
        print(f"  [{mark}] {d[0]} '{d[1]}' день {d[2]:02d}: отчёт={d[3]} расчёт={d[4]}")
    store.close()
    if unexpected:
        print(f"\nПРОВАЛ: {len(unexpected)} неизвестных расхождений")
        sys.exit(1)
    print("\nУСПЕХ: все расхождения — известные ручные корректировки автора отчёта.")


if __name__ == "__main__":
    main()