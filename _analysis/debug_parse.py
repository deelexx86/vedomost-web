# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"D:\Projects_LLM\rabota\vedomost-web")
from app.callsheet import parse_schedule_line, parse_callsheet

tests = [
    '9:15 - 11:00 съемка "Открытый эфир" (прямой эфир)',
    '12:00 - 13:00 - съемка пр. "Между тем" (гость)',
    '19.00 - 19.15 раскатка камер в камерный парк',
    '19.00 - 21.00 съемка программы Фетисов (8 гостей)',
    '21:00 - 23:30 перестановка декораций на пр. "Здравствуйте, товарищи"',
    '7.20 - подача напряжения на диммерную',
    '11.00 - 11:50 сведение камер',
    '8.10 - 8.45 - сведение камер',
]
for t in tests:
    print(parse_schedule_line(t), "<-", t[:60])

print()
cs = parse_callsheet(r"D:\Projects_LLM\rabota\vedomost-web\В Л  01 10 2026_Пав1_съемка_ОЭ МТ ОЭ _Пав2 съемка Фетисов.xlsx")
print("--- pav1 events ---")
for e in cs.pavilions[1].events:
    print(e.row, e.start, e.end, e.kind, e.program, "|", e.text[:70])
print("--- pav2 events ---")
for e in cs.pavilions[2].events:
    print(e.row, e.start, e.end, e.kind, e.program, "|", e.text[:70])