# -*- coding: utf-8 -*-
"""Quick sanity test: parse+compute several October days, compare with target report."""
import json, os, sys, glob

sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
from app.callsheet import parse_callsheet
from app.calc import compute_callsheet, minutes_to_hm

BASE = r"D:\Projects_LLM\rabota\vedomost-web"

# Ожидаемые значения из целевого отчёта (минуты)
EXPECTED = {
    "2026-10-01": {1: {"ОЭ": 595, "МТ": 120, "смена": 715},
                   2: {"Фетисов": 310, "Здравствуйте, товарищи": 150, "смена": 460}},
    "2026-10-02": {2: {"Здравствуйте, товарищи": 765, "смена": 765}},
    "2026-10-04": {1: {"ОЭ": 20, "СУ": 255, "смена": 275}},
    "2026-10-05": {1: {"ОЭ": 470, "МТ": 240, "СУ": 270, "смена": 980},
                   2: {"Тактичные люди": 345, "смена": 345}},
    "2026-10-09": {2: {"Здравствуйте, товарищи": 450, "Наши люди": 120, "смена": 570}},
    "2026-10-15": {1: {"ОЭ": 570, "МТ": 120, "смена": 690}},
    "2026-10-22": {1: {"ОЭ": 405, "СУ": 300, "смена": 705}},  # МТ=120 в отчёте — аномалия двойного учёта
}

def find_file(day):
    pats = [f"*{day:02d}.10.2026*.xlsx", f"*{day:02d}_10_2026*.xlsx", f"*{day:02d} 10 2026*.xlsx", f"*{day:02d}.10_2026*.xlsx"]
    for p in pats:
        g = glob.glob(os.path.join(BASE, p))
        g = [x for x in g if "Вызывные листы" not in x]
        if g:
            return g[0]
    return None

out = {}
for day_str, exp in EXPECTED.items():
    day = int(day_str.split("-")[2])
    f = find_file(day)
    if not f:
        print(f"!! файл не найден для {day_str}")
        continue
    cs = parse_callsheet(f)
    results = compute_callsheet(cs)
    print("=" * 70)
    print(f"{day_str} | {os.path.basename(f)[:60]} | date={cs.doc_date} ({cs.date_source})")
    for pav, r in results.items():
        print(f"  pav{pav}: shift={r.shift_minutes} ({minutes_to_hm(r.shift_minutes)}) rows={r.row_minutes}")
        for b in r.blocks:
            print(f"     block {b.program:28s} {minutes_to_hm(b.start)}-{minutes_to_hm(b.end)} = {b.minutes:4d} [{b.kind}] rows={b.event_rows} {b.notes}")
        for w in r.warnings:
            print(f"     WARN: {w}")
        if r.unattributed:
            print(f"     unattributed: {[(u['row'], u['text'][:50]) for u in r.unattributed]}")
    # сравнение
    for pav, exp_rows in exp.items():
        r = results.get(pav)
        if r is None:
            print(f"  !! pav{pav} не рассчитан")
            continue
        for k, v in exp_rows.items():
            if k == "смена":
                got = r.shift_minutes
            else:
                got = r.row_minutes.get(k, 0)
            status = "OK " if got == v else "DIFF"
            print(f"  [{status}] {day_str} pav{pav} {k}: расчёт={got} отчёт={v}")