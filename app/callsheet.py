# -*- coding: utf-8 -*-
"""
Парсинг файлов вызывных листов (xlsx).

Извлекает из каждого файла:
  - дату (приоритет: имя файла, затем ячейка заголовка);
  - два павильона (1 = АСБ-1, колонки B..K; 2 = АСБ-2, колонки L..U);
  - описание работ павильона;
  - строки расписания ("Распорядок съемочного дня") с распознанным временем;
  - классификацию строк: подготовка / съемка (передача) / раскатка камер /
    лебедки / висящая строка с названием передачи / прочее.

Файлы только читаются.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field, asdict
from datetime import date
from typing import Optional

import openpyxl

# ---------------------------------------------------------------------------
# Словари соответствий
# ---------------------------------------------------------------------------

# Канонические имена строк отчёта для павильона 1 (лист "АСБ-1")
PAV1_CATEGORIES = ["ОЭ", "МТ", "СУ", "Лебедки"]

# Канонические имена строк отчёта для павильона 2 (лист "АСБ-2")
PAV2_PROGRAMS_DEFAULT = [
    "Фетисов", "Здравствуйте, товарищи", "Наши люди", "Секретные материалы",
    "Своя музыка", "Тактичные люди", "Легенды армии", "Защитный механизм",
    "Неслабый пол", "Трибунал", "Код доступа", "Скрытые угрозы",
]

# Алиасы -> каноническое имя. Lowercase, без ё/е различий на входе.
ALIASES_PAV1 = {
    "открытый эфир": "ОЭ", "от. эфир": "ОЭ", "от эфир": "ОЭ", "оэ": "ОЭ",
    "открытый эфир (прямой эфир)": "ОЭ",
    "между тем": "МТ", "мт": "МТ", "между тем (живой гость в студии)": "МТ",
    "сегодня утром": "СУ", "сег. утр": "СУ", "сег утро": "СУ", "сег": "СУ",
    "сегодня утром (запись)": "СУ",
    "лебедки": "Лебедки", "лебедка": "Лебедки",
}

ALIASES_PAV2 = {
    "фетисов": "Фетисов",
    "здравствуйте, товарищи": "Здравствуйте, товарищи",
    "здравствуйте товарищи": "Здравствуйте, товарищи",
    "здр": "Здравствуйте, товарищи",
    "здравствуйте": "Здравствуйте, товарищи",
    "наши люди": "Наши люди",
    "секретные материалы": "Секретные материалы",
    "секр. мат": "Секретные материалы",
    "секр мат": "Секретные материалы",
    "секретные": "Секретные материалы",
    "своя музыка": "Своя музыка",
    "св": "Своя музыка",
    "тактичные люди": "Тактичные люди",
    "легенды армии": "Легенды армии",
    "защитный механизм": "Защитный механизм",
    "неслабый пол": "Неслабый пол",
    "трибунал": "Трибунал",
    "код доступа": "Код доступа",
    "кд": "Код доступа",
    "скрытые угрозы": "Скрытые угрозы",
    "скр. угрозы": "Скрытые угрозы",
    "скр угрозы": "Скрытые угрозы",
    # "Пантеон" — рабочее название в вызывных листах; в отчёте — "Легенды армии"
    "пантеон": "Легенды армии",
}

_MONTHS_RU = {
    1: "янв", 2: "фев", 3: "мар", 4: "апр", 5: "май", 6: "июн",
    7: "июл", 8: "авг", 9: "сен", 10: "окт", 11: "ноя", 12: "дек",
}
MONTH_NAMES_RU = {
    1: "январь", 2: "февраль", 3: "март", 4: "апрель", 5: "май", 6: "июнь",
    7: "июль", 8: "август", 9: "сентябрь", 10: "октябрь", 11: "ноябрь", 12: "декабрь",
}

_RE_DATE_FILE = re.compile(r"(\d{1,2})[\s._]+(\d{1,2})[\s._]+(\d{4})")
_RE_DATE_CELL = re.compile(r"(\d{1,2})\s+(январ|феврал|март|апрел|ма[йя]|июн|июл|август|сентябр|октябр|ноябр|декабр)", re.I)
_MONTH_CELL = {m: i + 1 for i, m in enumerate(
    ["январ", "феврал", "март", "апрел", "ма", "июн", "июл", "август", "сентябр", "октябр", "ноябр", "декабр"])}

# Временные префиксы строк расписания: "7.30", "7:30:00", "08.00"
_RE_TIME_PREFIX = re.compile(
    r"^\s*(\d{1,2})\s*[.:]\s*(\d{2})(?:\s*[.:]\s*(\d{2}))?\s*"
)
# Разделители между временем начала и конца: "-", "–", "—", "до"
_RE_DASH = r"\s*(?:-|–|—|до)\s*"
_RE_DASH_OPT = r"(?:\s*(?:-|–|—|до)\s*)?"


def parse_date_from_filename(name: str) -> Optional[date]:
    """Дата из имени файла: '01 10 2026', '02.10.2026', '09_10_2026', '17.10_2026'."""
    m = _RE_DATE_FILE.search(name)
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if 1 <= mo <= 12 and 2000 <= y <= 2100 and 1 <= d <= 31:
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    return None





def _hhmm_to_min(h: str, m: str, s: Optional[str]) -> Optional[int]:
    try:
        hh, mm = int(h), int(m)
    except (TypeError, ValueError):
        return None
    if hh > 48:  # защита от мусора
        return None
    return hh * 60 + mm


def parse_schedule_line(text: str) -> tuple[Optional[int], Optional[int], str]:
    """
    Разбирает строку расписания.
    Возвращает (start_min, end_min, описание).
    Поддерживает: '7.30 - 8.10 правка света', '8.15 - проверка ...',
    '9:15 - 11:00 съемка ...', '8.10 - 8.45 - сведение камер',
    '21:00 - 23:30 перестановка ...', '15.00 - 17.00 ...'.
    """
    t = (text or "").strip()
    m = _RE_TIME_PREFIX.match(t)
    if not m:
        return None, None, t
    start = _hhmm_to_min(m.group(1), m.group(2), m.group(3))
    rest = t[m.end():]
    # отделяем конечное время, если есть (после него может быть второй дефис или текст)
    end = None
    m2 = re.match(r"^" + _RE_DASH + r"(\d{1,2})\s*[.:]\s*(\d{2})(?:\s*[.:]\s*(\d{2}))?\s*" + _RE_DASH_OPT, rest)
    if m2:
        end = _hhmm_to_min(m2.group(1), m2.group(2), m2.group(3))
        rest = rest[m2.end():]
    elif re.match(r"^" + _RE_DASH, rest):
        # дефис есть, но за ним не время — отбрасываем один дефис
        rest = re.sub(r"^" + _RE_DASH, "", rest, count=1)
    desc = rest.strip(" -–—\t")
    return start, end, desc


def normalize_name(name: str) -> str:
    """Нормализация названия передачи для сравнения с алиасами."""
    s = (name or "").strip().lower()
    s = s.replace("ё", "е")
    s = re.sub(r"[«»\"'()`]", "", s)
    s = re.sub(r"\s+", " ", s)
    return s


def match_program(text: str, pavilion: int) -> Optional[str]:
    """
    Ищет название передачи в тексте строки.
    Возвращает каноническое имя (row) или None.
    Приоритет: 1) алиасы в полном тексте (длиннее = точнее);
    2) название в кавычках (новая строка, если алиасов нет);
    3) шаблон 'на пр X' / 'для программы X'.
    """
    s = normalize_name(text)
    if not s:
        return None
    aliases = ALIASES_PAV1 if pavilion == 1 else ALIASES_PAV2

    # 1) алиасы как подстроки в полном тексте (длинные сначала)
    for a in sorted(aliases, key=len, reverse=True):
        if re.search(r"(?<![a-zа-я])" + re.escape(a) + r"(?![a-zа-я])", s):
            return aliases[a]

    # 2) название в кавычках
    quoted = re.findall(r"[\"«]([^\"»]{3,60})[\"»]", text or "")
    for q in quoted:
        qn = normalize_name(q)
        for a, canon in aliases.items():
            if qn == a or qn.startswith(a) or a.startswith(qn):
                return canon
        if len(qn) > 3:
            return q.strip()

    # 3) явное указание 'на пр. X' / 'программы X' / 'передачи X'
    m = re.search(r"(?:на\s+пр\.?|пр\.?|программы|передачи|передаче|для\s+программы)\s+[\"«]?([a-zA-Zа-яА-ЯёЁ .,()-]{3,50})", text or "")
    if m:
        cand = normalize_name(m.group(1))
        for a, canon in aliases.items():
            if cand.startswith(a) or a.startswith(cand):
                return canon
        if len(cand) > 3:
            return m.group(1).strip()
    return None


_SHOOT_KW = re.compile(r"съемк|сьемк|с-ка|запись|эфир|тракт|трансляц", re.I)
_ROLLOUT_KW = re.compile(r"раскатк", re.I)
_WINCH_KW = re.compile(r"лебед|дебед|талей|талы|завес", re.I)
# Явная привязка деятельности к передаче: 'на пр. X', 'для программы X', 'пр "X"' и т.п.
_ATTRIB_KW = re.compile(
    r"(?:на|для|после|к)\s+(?:пр\.?|программ|передач|основную| рубрик)"
    r"|(?:^|[\s(])пр\.?\s+[\"«A-Za-zА-Яа-яЁё]", re.I)
_PREP_ACTION_KW = re.compile(
    r"правка|перестановк|подготовка|подача напряжения|проверка|сведение камер| "
    r"установка|инсталяц|настройка|монтаж|демонтаж|обслуживание|ремонт|замена|погрузка| "
    r"тест|репетиц|прогон|озвучк|замер|разметк|указател|расстановк|сборка|разборка| "
    r"подачи напряжения|жизнеобеспечен", re.I)
_PREP_KW = _PREP_ACTION_KW  # совместимость


def classify(desc: str, pavilion: int) -> tuple[str, Optional[str]]:
    """
    Классифицирует описание строки расписания.
    Возвращает (kind, program):
      kind: 'rollout' | 'winches' | 'named' | 'shoot' | 'prep' | 'other'
      program: каноническое имя, если определяется.
    'named' — деятельность с явным названием передачи И действие-подготовка
    ("правка декорации на пр. X", "перестановка ... для программы X",
    "демонтаж декорации пр X") — активность этой передачи (R5).
    Строки съёмки/записи/тракта/ эфира — 'shoot' даже если contain "пр. X".
    """
    d = (desc or "").strip()
    if _ROLLOUT_KW.search(d):
        return "rollout", None
    if _WINCH_KW.search(d):
        return "winches", "Лебедки"
    named = match_program(d, pavilion)
    is_prep_action = bool(_PREP_ACTION_KW.search(d))
    is_shoot = bool(_SHOOT_KW.search(d))
    is_attrib = bool(named) and bool(_ATTRIB_KW.search(d))
    if is_attrib and is_prep_action:
        # деятельность-подготовка с явным названием передачи — активность передачи (R5).
        # Проверка раньше shoot: в названии "Открытый эфир" есть "эфир",
        # но "правка декорации на пр. Эфир" — это не съёмка.
        return "named", named
    if is_shoot:
        return "shoot", named
    if is_prep_action:
        return "prep", named
    return "other", named


@dataclass
class Event:
    row: int
    start: Optional[int]      # минуты от 00:00
    end: Optional[int]
    text: str                 # исходный текст строки
    desc: str                 # описание без времени
    resp: str
    kind: str = "other"       # prep|shoot|rollout|winches|named|other
    program: Optional[str] = None

    def to_dict(self):
        return asdict(self)


@dataclass
class PavilionData:
    pavilion: int                       # 1 или 2
    desc: Optional[str] = None          # описание работ ("съемка ...", "Дежурный режим")
    vyhod: Optional[str] = None         # время выхода техники на точку
    motor: Optional[str] = None
    stop: Optional[str] = None
    events: list[Event] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self):
        return {
            "pavilion": self.pavilion, "desc": self.desc, "vyhod": self.vyhod,
            "motor": self.motor, "stop": self.stop,
            "events": [e.to_dict() for e in self.events], "warnings": self.warnings,
        }


@dataclass
class CallSheet:
    source_file: str
    doc_date: Optional[date]
    date_source: str                    # 'filename' | 'cell' | 'none'
    pavilions: dict[int, PavilionData] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self):
        return {
            "source_file": self.source_file,
            "doc_date": self.doc_date.isoformat() if self.doc_date else None,
            "date_source": self.date_source,
            "pavilions": {str(k): v.to_dict() for k, v in self.pavilions.items()},
            "warnings": self.warnings,
        }


def _find_anchor(ws, pattern: str, max_row: int = 90) -> Optional[tuple[int, int]]:
    rx = re.compile(pattern, re.I)
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_row)):
        for cell in row:
            if cell.value and rx.search(str(cell.value)):
                return cell.row, cell.column
    return None


def _collect_rasp(ws, anchor_row: int, col: int, resp_col: int, warnings: list, tag: str) -> list[Event]:
    events = []
    r = anchor_row + 1
    v = ws.cell(row=r, column=col).value
    if v and "происходит" in str(v):
        r += 1
    empty_streak = 0
    while r <= ws.max_row:
        b = ws.cell(row=r, column=col).value
        resp = ws.cell(row=r, column=resp_col).value
        b_s = str(b).strip() if b is not None else ""
        resp_s = str(resp).strip() if resp is not None else ""
        # строка может принадлежать соседней колонке (например, ответственный в другой колонке)
        if not b_s:
            # проверим, нет ли в этой строке текста в пределах блока павильона
            nearby = ""
            for cc in range(col, col + 10):
                if cc == col:
                    continue
                vv = ws.cell(row=r, column=cc).value
                if vv and str(vv).strip():
                    nearby = str(vv).strip()
                    break
            if not nearby:
                empty_streak += 1
                if empty_streak >= 4:
                    break
                r += 1
                continue
            b_s = nearby
        empty_streak = 0
        start, end, desc = parse_schedule_line(b_s)
        if start is None and not re.match(r"^\d", b_s):
            # строка без времени — продолжающее описание; пропускаем с предупреждением
            warnings.append(f"{tag}: строка {r} без времени: {b_s[:80]}")
        elif start is None:
            warnings.append(f"{tag}: не удалось распарсить время в строке {r}: {b_s[:80]}")
        kind, program = classify(desc, 1 if col <= 11 else 2)
        events.append(Event(row=r, start=start, end=end, text=b_s, desc=desc,
                            resp=resp_s, kind=kind, program=program))
        r += 1
    return events


def parse_callsheet(path: str) -> CallSheet:
    """Парсит один файл вызывного листа. Только чтение."""
    import os
    fname = os.path.basename(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = None
    for cand in wb.worksheets:
        if "вызывн" in cand.title.lower():
            ws = cand
            break
    if ws is None:
        ws = wb.worksheets[0]

    cs = CallSheet(source_file=fname, doc_date=None, date_source="none")

    # --- дата: сначала имя файла, затем ячейка ---
    d = parse_date_from_filename(fname)
    if d:
        cs.doc_date = d
        cs.date_source = "filename"
    else:
        # ищем ячейку с датой
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10)):
            for cell in row:
                if cell.value is None:
                    continue
                s = str(cell.value)
                if re.search(r"\d{1,2}\s+(январ|феврал|март|апрел|ма[йя]|июн|июл|август|сентябр|октябр|ноябр|декабр)", s, re.I):
                    m = re.search(r"(\d{1,2})\s+(\S+?)(?:\s+(\d{4}))?", s)
                    if m:
                        day = int(m.group(1))
                        mon_word = m.group(2).lower()
                        year = int(m.group(3)) if m.group(3) else None
                        month = None
                        for key, mo in _MONTH_CELL.items():
                            if mon_word.startswith(key):
                                month = mo
                                break
                        if month and year:
                            try:
                                cs.doc_date = date(year, month, day)
                                cs.date_source = "cell"
                            except ValueError:
                                pass
                    break
            if cs.doc_date:
                break
    if cs.doc_date is None:
        cs.warnings.append("Дата не определена ни из имени файла, ни из ячейки")

    # --- якоря павильонов и расписаний ---
    a_pav1 = _find_anchor(ws, r"1\s*ПАВИЛЬОН")
    a_pav2 = _find_anchor(ws, r"2\s*ПАВИЛЬОН")
    a_rasp1 = _find_anchor(ws, r"РАСПОРЯДОК", max_row=90)
    # распорядок ищем отдельно для левой и правой половины
    rasp1 = rasp2 = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 90)):
        for cell in row:
            if cell.value and "РАСПОРЯДОК" in str(cell.value).upper():
                if cell.column <= 11 and rasp1 is None:
                    rasp1 = cell.row
                elif cell.column > 11 and rasp2 is None:
                    rasp2 = cell.row

    # разделная колонка: если якорей павильонов нет — используем середины листа
    if a_pav1 is None and a_pav2 is None:
        a_pav1 = (1, 2)
        a_pav2 = (1, 12)
        cs.warnings.append("Не найдены заголовки павильонов — используется разделение колонок B..K / L..U")

    # --- описания работ ---
    def desc_after(anchor_row, col):
        if not anchor_row:
            return None
        for r in range(anchor_row + 1, min(anchor_row + 5, ws.max_row + 1)):
            v = ws.cell(row=r, column=col).value
            if v and str(v).strip() and "ПАВИЛЬОН" not in str(v).upper() and "РАСПОРЯДОК" not in str(v).upper():
                return str(v).strip()
        return None

    p1 = PavilionData(pavilion=1, desc=desc_after(a_pav1[0] if a_pav1 else None, 2))
    p2 = PavilionData(pavilion=2, desc=desc_after(a_pav2[0] if a_pav2 else None, 12))

    # --- выходные данные (выход техники / мотор / стоп мотор) рядом с якорями ---
    def header_fields(anchor_row, col_lo, col_hi, pav):
        if not anchor_row:
            return
        pd = p1 if pav == 1 else p2
        for row in ws.iter_rows(min_row=anchor_row, max_row=min(anchor_row + 8, ws.max_row)):
            for cell in row:
                if not (col_lo <= cell.column <= col_hi):
                    continue
                v = cell.value
                if v is None:
                    continue
                s = str(v).strip()
                sl = s.lower()
                times = []
                for c2 in range(cell.column + 1, min(cell.column + 22, col_hi + 1)):
                    v2 = ws.cell(row=cell.row, column=c2).value
                    if v2 is not None and str(v2).strip():
                        times.append(str(v2).strip())
                if sl.startswith("выход техники") and not pd.vyhod:
                    pd.vyhod = times[0] if times else None
                elif sl.startswith("мотор") and not sl.startswith("стоп") and not pd.motor:
                    pd.motor = "/".join(times) if times else None
                elif sl.startswith("стоп мотор") and not pd.stop:
                    pd.stop = "/".join(times) if times else None

    header_fields(a_pav1[0] if a_pav1 else None, 2, 11, 1)
    header_fields(a_pav2[0] if a_pav2 else None, 12, 21, 2)

    # --- расписания ---
    if rasp1:
        p1.events = _collect_rasp(ws, rasp1, 2, 11, p1.warnings, "pav1")
    if rasp2:
        p2.events = _collect_rasp(ws, rasp2, 12, 21, p2.warnings, "pav2")

    if not p1.events and p1.desc and "дежур" in p1.desc.lower():
        p1.warnings.append("Павильон 1: дежурный режим, расписание отсутствует")
    if not p2.events and p2.desc and "дежур" in p2.desc.lower():
        p2.warnings.append("Павильон 2: дежурный режим, расписание отсутствует")

    cs.pavilions = {1: p1, 2: p2}
    wb.close()
    return cs


if __name__ == "__main__":
    import json, sys, glob, os
    BASE = r"D:\Projects_LLM\rabota\vedomost-web"
    files = [f for f in sorted(glob.glob(os.path.join(BASE, "*.xlsx")))
             if "Вызывные листы окт" not in os.path.basename(f)]
    out = []
    for f in files[:3]:
        cs = parse_callsheet(f)
        out.append(cs.to_dict())
    print(json.dumps(out, ensure_ascii=False, indent=1)[:6000])