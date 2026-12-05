# -*- coding: utf-8 -*-
"""
Генерация месячной ведомости "Вызывные листы <месяц>.xlsx" в формате целевого
отчёта "Вызывные листы окт.xlsx", а также сборка структурированных данных
месяца для UI-предпросмотра.

Формат листа (оба листа одинаковы по структуре):
  строка 1: A="Дата", B..= даты месяца (числовой формат мм-мм-гг), посл.="Всего"
  строка 2: A="Наим", B..="мин"
  строки 3..3+N-1: категории/передачи (значения в минутах; AG=SUM)
  строка-разделитель: AG=SUM(AG3:AG...)
  строка "Всего": по дням SUM строк выше, AG=SUM
  строка "Продолжительность смены": значения по дням, AG=SUM
  строка "Количество смен": формула =B<смена>/600, AG=SUM
  строка "Количество смен" (округлённая): значения, AG=SUM

Значения: автоматические (сумма минут блоков за день) с перекрытием ручными
корректировками (overrides).
"""
from __future__ import annotations

import calendar
import io
from datetime import date, datetime
from typing import Optional

import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .callsheet import PAV1_CATEGORIES, PAV2_PROGRAMS_DEFAULT, _MONTHS_RU, MONTH_NAMES_RU
from .store import Store

THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BOLD = Font(name="Calibri", size=11, bold=True)
NORMAL = Font(name="Calibri", size=11)
CENTER = Alignment(horizontal="center", vertical="center")


def round_half_up(x: float, ndigits: int = 1) -> float:
    """Округление как в Excel (от нуля), а не банковское Python."""
    import math
    factor = 10 ** ndigits
    return math.floor(abs(x) * factor + 0.5) / factor * (1 if x >= 0 else -1)


def month_key(d: date) -> str:
    return f"{d.year:04d}-{d.month:02d}"


def month_label(key: str) -> str:
    y, m = key.split("-")
    return f"{MONTH_NAMES_RU.get(int(m), m)} {y}"


def month_abbr(key: str) -> str:
    return _MONTHS_RU.get(int(key.split("-")[1]), "")


def days_of_month(key: str) -> list[date]:
    y, m = int(key[:4]), int(key[5:7])
    n = calendar.monthrange(y, m)[1]
    return [date(y, m, d) for d in range(1, n + 1)]


def collect_month(store: Store, month: str) -> dict:
    """
    Структурированные данные месяца для UI и генерации отчёта.
    Возвращает: {month, label, abbr, days, pav1: {row, values, manual, shift...},
                 pav2: {...}, files: [...], warnings: [...]}
    """
    days = days_of_month(month)
    day_strs = [d.isoformat() for d in days]
    day_index = {ds: i for i, ds in enumerate(day_strs)}

    day_records = store.list_days(month)
    overrides = {(o["sheet"], o["row_name"], o["date"]): o for o in store.list_overrides(month)}

    # строки: АСБ-1 фиксированные; АСБ-2 — стандартный набор + новые из данных
    pav_rows = {1: list(PAV1_CATEGORIES), 2: list(PAV2_PROGRAMS_DEFAULT)}
    for rec in day_records:
        if rec["pavilion"] != 2 or not rec["result"]:
            continue
        for name in rec["result"].get("row_minutes", {}):
            if name not in pav_rows[2]:
                pav_rows[2].append(name)
    order2 = store.get_row_order(month, "АСБ-2")
    if order2:
        # только известные имена; фантомные строки из сохранённого порядка отбрасываются
        known = [n for n in order2 if n in pav_rows[2]]
        extra = [n for n in pav_rows[2] if n not in known]
        pav_rows[2] = known + extra

    def build_sheet(pav: int, sheet_name: str):
        rows = []
        for row_name in pav_rows[pav]:
            values = {}
            manual = {}
            for ds in day_strs:
                auto = 0
                found = False
                for rec in day_records:
                    if rec["date"] == ds and rec["pavilion"] == pav and rec["result"]:
                        v = rec["result"].get("row_minutes", {}).get(row_name)
                        if v:
                            auto += v
                            found = True
                ov = overrides.get((sheet_name.split()[0], row_name, ds))
                if ov is not None:
                    values[ds] = ov["minutes"]
                    manual[ds] = True
                elif found and auto:
                    values[ds] = auto
                    manual[ds] = False
            rows.append({"name": row_name, "values": values, "manual": manual})
        # смена
        shift_values = {}
        shift_manual = {}
        shift_auto = {}
        for ds in day_strs:
            auto_shift = None
            for rec in day_records:
                if rec["date"] == ds and rec["pavilion"] == pav and rec["result"]:
                    s = rec["result"].get("shift_minutes")
                    if s:
                        auto_shift = s if auto_shift is None else max(auto_shift, s)
            ov = overrides.get((sheet_name.split()[0], "__shift__", ds))
            if ov is not None:
                shift_values[ds] = ov["minutes"]
                shift_manual[ds] = True
            elif auto_shift:
                shift_values[ds] = auto_shift
                shift_manual[ds] = False
                shift_auto[ds] = auto_shift
        return {"sheet": sheet_name, "rows": rows,
                "shift": {"values": shift_values, "manual": shift_manual, "auto": shift_auto}}

    pav1 = build_sheet(1, f"АСБ-1 {month_abbr(month)}")
    pav2 = build_sheet(2, f"АСБ-2 {month_abbr(month)}")

    files = sorted({(rec["source_file"] or "", rec["date"], rec["pavilion"], rec["parsed_at"])
                    for rec in day_records})
    warnings = []
    for rec in day_records:
        if rec["result"]:
            for w in rec["result"].get("warnings", []):
                warnings.append({"date": rec["date"], "pavilion": rec["pavilion"],
                                 "file": rec["source_file"], "text": w})
    return {"month": month, "label": month_label(month), "abbr": month_abbr(month),
            "days": day_strs, "pav1": pav1, "pav2": pav2,
            "files": [{"source_file": f[0], "date": f[1], "pavilion": f[2], "parsed_at": f[3]}
                      for f in files],
            "warnings": warnings}


def _write_sheet(ws, md_sheet: dict, days: list[str], month: str):
    n_days = len(days)
    last_col = 1 + n_days            # B..(1+n)
    total_col = last_col + 1         # посл. колонка "Всего"
    total_letter = get_column_letter(total_col)

    # строка 1: даты
    ws.cell(row=1, column=1, value="Дата")
    for i, ds in enumerate(days):
        c = ws.cell(row=1, column=2 + i, value=datetime.fromisoformat(ds))
        c.number_format = "mm-dd-yy"
    ws.cell(row=1, column=total_col, value="Всего")
    # строка 2
    ws.cell(row=2, column=1, value="Наим")
    for i in range(n_days + 1):
        ws.cell(row=2, column=2 + i, value="мин")

    rows = md_sheet["rows"]
    first_data_row = 3
    last_data_row = 3 + len(rows) - 1
    spacer_row = last_data_row + 1
    total_row = spacer_row + 1
    shift_row = total_row + 1
    shifts_row = shift_row + 1
    rounded_row = shifts_row + 1

    # строки категорий
    for ri, row in enumerate(rows):
        r = first_data_row + ri
        ws.cell(row=r, column=1, value=row["name"])
        for i, ds in enumerate(days):
            v = row["values"].get(ds)
            if v is not None:
                ws.cell(row=r, column=2 + i, value=int(v))
        ws.cell(row=r, column=total_col,
                value=f"=SUM(B{r}:{get_column_letter(last_col)}{r})")

    # разделитель
    ws.cell(row=spacer_row, column=total_col,
            value=f"=SUM({total_letter}{first_data_row}:{total_letter}{last_data_row})")

    # Всего по дням
    ws.cell(row=total_row, column=1, value="Всего")
    for i in range(n_days):
        col = get_column_letter(2 + i)
        ws.cell(row=total_row, column=2 + i,
                value=f"=SUM({col}{first_data_row}:{col}{last_data_row})")
    ws.cell(row=total_row, column=total_col,
            value=f"=SUM(B{total_row}:{get_column_letter(last_col)}{total_row})")

    # Продолжительность смены
    ws.cell(row=shift_row, column=1, value="Продолжительность смены")
    for i, ds in enumerate(days):
        v = md_sheet["shift"]["values"].get(ds)
        if v is not None:
            ws.cell(row=shift_row, column=2 + i, value=int(v))
    ws.cell(row=shift_row, column=total_col,
            value=f"=SUM(B{shift_row}:{get_column_letter(last_col)}{shift_row})")

    # Количество смен (формула)
    ws.cell(row=shifts_row, column=1, value="Количество смен")
    for i in range(n_days):
        col = get_column_letter(2 + i)
        ws.cell(row=shifts_row, column=2 + i, value=f"={col}{shift_row}/600")
    ws.cell(row=shifts_row, column=total_col,
            value=f"=SUM(B{shifts_row}:{get_column_letter(last_col)}{shifts_row})")

    # Количество смен (округлённое, half-up как в Excel)
    ws.cell(row=rounded_row, column=1, value="Количество смен")
    for i, ds in enumerate(days):
        v = md_sheet["shift"]["values"].get(ds)
        if v is not None:
            rounded = round_half_up(v / 600, 1)
            ws.cell(row=rounded_row, column=2 + i, value=rounded)
    ws.cell(row=rounded_row, column=total_col,
            value=f"=SUM(B{rounded_row}:{get_column_letter(last_col)}{rounded_row})")

    # ---------------------------------------------------------------- стили
    max_row = rounded_row
    max_col = total_col
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            cell.font = NORMAL
    # заголовки
    for c in range(1, max_col + 1):
        ws.cell(row=1, column=c).font = BOLD
        ws.cell(row=1, column=c).alignment = CENTER
        ws.cell(row=2, column=c).font = BOLD
        ws.cell(row=2, column=c).alignment = CENTER
    # колонка AG жирным
    for r in range(1, max_row + 1):
        ws.cell(row=r, column=total_col).font = BOLD
    # строка смены жирным
    for c in range(1, max_col + 1):
        ws.cell(row=shift_row, column=c).font = BOLD
    # округлённые смены — формат 0.00
    for c in range(2, max_col + 1):
        ws.cell(row=rounded_row, column=c).number_format = "0.0"
        ws.cell(row=shifts_row, column=c).number_format = "0.00"

    # ширины колонок (как в целевом отчёте)
    ws.column_dimensions["A"].width = 26.86
    for i in range(n_days):
        ws.column_dimensions[get_column_letter(2 + i)].width = 12.86
    ws.column_dimensions[total_letter].width = 14.43
    ws.freeze_panes = "B3"


def build_report_bytes(store: Store, month: str) -> bytes:
    """Генерирует xlsx ведомости за месяц; возвращает байты файла."""
    md = collect_month(store, month)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for pav_key in ("pav1", "pav2"):
        sheet = md[pav_key]
        ws = wb.create_sheet(title=sheet["sheet"][:31])
        _write_sheet(ws, sheet, md["days"], month)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()