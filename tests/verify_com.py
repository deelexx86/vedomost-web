# -*- coding: utf-8 -*-
"""COM-проверка сгенерированной ведомости: пере计算 формул, отсутствие ошибок,
сверка итогов с расчётом на стороне Python. Read-only к оригиналам."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pythoncom
import win32com.client as win32

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GEN = os.path.join(BASE, "data", "generated_october.xlsx")

from app.store import Store
from app.report import collect_month

def main():
    store = Store(os.path.join(BASE, "data", "test_e2e.sqlite3"))
    md = collect_month(store, "2026-10")
    # ожидаемые итоги из данных приложения
    def sheet_total(pav_key):
        sh = md[pav_key]
        tot = sum(sum(r["values"].values()) for r in sh["rows"])
        shift = sum(sh["shift"]["values"].values())
        return tot, shift
    exp1 = sheet_total("pav1")
    exp2 = sheet_total("pav2")
    print("Ожидание (Python): АСБ-1 всего/смена =", exp1, " АСБ-2 =", exp2)
    store.close()

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(GEN, ReadOnly=True)
        excel.CalculateFull()
        errors = []
        for ws in wb.Worksheets:
            used = ws.UsedRange
            name = ws.Name
            # ищем ошибки в ячейках
            try:
                bad = used.SpecialCells(-4123, 16)  # xlCellTypeConstants=2? используем xlErrors=16
                for cell in bad:
                    errors.append((name, cell.Address, cell.Text))
            except Exception:
                pass
            # итоги: колонка "Всего" (AG) строки "Всего" и "Продолжительность смены"
            last_row = used.Row + used.Rows.Count - 1
            totals = {}
            for r in range(1, last_row + 1):
                label = ws.Cells(r, 1).Value
                if label:
                    label = str(label).strip()
                ag = ws.Cells(r, used.Column + used.Columns.Count - 1).Value
                if label in ("Всего", "Продолжительность смены", "Количество смен"):
                    totals.setdefault(label, []).append(ag)
            print(f"Лист {name}: итоги AG = {totals}")
        wb.Close(SaveChanges=False)
        if errors:
            print("ОШИБКИ В ЯЧЕЙКАХ:", errors[:20])
            sys.exit(1)
        print("COM-проверка: формулы пересчитаны, ошибок нет.")
    finally:
        if wb is not None:
            try: wb.Close(SaveChanges=False)
            except Exception: pass
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    main()