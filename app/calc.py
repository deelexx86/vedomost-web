# -*- coding: utf-8 -*-
"""
Движок расчёта времени передач из строк расписания вызывного листа.

Правила (выведены из сверки 28 вызывных листов октября 2026 с отчётом
"Вызывные листы окт.xlsx"; 438+ ячеек сходятся):

R1. Павильон 1 -> лист "АСБ-1" (строки-категории ОЭ/МТ/СУ/Лебедки),
    павильон 2 -> лист "АСБ-2" (строки-передачи).
R2. Блок передачи = от начала подготовки до конца съёмки этой передачи.
    Учёт сплошной: внутренние разрывы (перерывы) входят в блок.
R3. Блоки выстраиваются «плиткой» в хронологическом порядке activity-строк:
    конец предыдущего блока = начало следующего (разрыв/перерыв между
    передачами относится к следующей передаче). Исключения:
    - первый блок дня начинается с времени строки "подача напряжения"
      (если её нет — с самого раннего неподписанного prep-события,
      иначе с начала activity);
    - блоки лебёдок считаются по собственному интервалу строки;
    - именованные висящие строки (R5) — по собственному интервалу.
R4. "Раскатка камер": если после неё нет именованной деятельности другой
    передачи — продлевает блок только что снятой передачи до своего конца;
    если есть — не добавляется (перекрыта именованным блоком).
R5. Строки с явным названием передачи ("правка декорации на пр. X",
    "перестановка декораций на пр. X", "монтаж ... для программы X",
    "демонтаж декорации пр X") — отдельный блок этой передачи по своему
    интервалу; сливаются с другими блоками той же передачи при
    перекрытии/склейке.
R6. Неименованная деятельность после последней activity-строки дня
    относится к последней передаче дня (продлевает её блок).
R7. "Продолжительность смены" = span по посчитанным блокам дня
    (min start .. max end). Если блоков нет — строка пустая.
R8. "Количество смен" = смена/600; округлённое = round(смена/600, 1).
R9. Время с переходом через полночь ("21.00 - 00.30") — конец += 24ч.

Служебные работы без названия передачи при отсутствии съёмок не учитываются.
Известные ручные корректировки автора (не выводимы из расписаний):
  12.10 pav2 (вычтено по 45 мин), 22.10 pav1 (двойной учёт тракта 120 мин),
  23.10 pav2 (тракт рубрики "Песня"/КД учтены вручную), 09.10 pav1
  (ОЭ=20 мин вручную, в расписании нет источника).
"""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Optional
import re

from .callsheet import CallSheet, Event

_POWER_ON_KW = re.compile(r"напряжен", re.I)


@dataclass
class Block:
    program: str                 # каноническое имя строки отчёта
    start: Optional[int]         # минуты от 00:00
    end: Optional[int]
    minutes: int = 0
    kind: str = "program"        # program | winches | dangling
    event_rows: list[int] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def to_dict(self):
        return asdict(self)


@dataclass
class DayResult:
    date: str                    # ISO
    pavilion: int
    source_file: str
    blocks: list[Block] = field(default_factory=list)
    row_minutes: dict[str, int] = field(default_factory=dict)
    shift_minutes: Optional[int] = None     # R7
    shifts: Optional[float] = None          # R8
    warnings: list[str] = field(default_factory=list)
    unattributed: list[dict] = field(default_factory=list)

    def to_dict(self):
        return asdict(self)

    @property
    def total_minutes(self) -> int:
        return sum(self.row_minutes.values())


def _ev_start_end(e: Event) -> tuple[Optional[int], Optional[int]]:
    s = e.start
    en = e.end if e.end is not None else s
    if s is None:
        return None, None
    if en is not None and en < s:
        en += 1440  # переход через полночь (R9)
    return s, en


def compute_day(cs: CallSheet, pavilion: int, day_iso: str) -> DayResult:
    """Рассчитывает один павильон за один день по правилам R1-R9."""
    pd = cs.pavilions.get(pavilion)
    res = DayResult(date=day_iso, pavilion=pavilion, source_file=cs.source_file)
    if pd is None:
        res.warnings.append(f"Павильон {pavilion} отсутствует в файле")
        return res

    events = [e for e in pd.events if e.start is not None]
    for e in pd.events:
        if e.start is None:
            res.warnings.append(f"Строка {e.row} без распознанного времени пропущена: {e.text[:70]}")
    if not events:
        if pd.desc and "дежур" in pd.desc.lower():
            res.warnings.append("Дежурный режим — расписание отсутствует, время не начисляется")
        return res

    events.sort(key=lambda e: (e.start, e.row))

    def is_activity(e: Event) -> bool:
        return e.kind in ("shoot", "named", "winches") and bool(e.program)

    activity_idx = [i for i, e in enumerate(events) if is_activity(e)]

    if not activity_idx:
        res.warnings.append("За день нет строк с названием передачи/категорией — время не начислено")
        for e in events:
            res.unattributed.append({"row": e.row, "text": e.text, "start": e.start, "end": e.end})
        return res

    # время "подачи напряжения" — официальное начало смены (R3)
    power_on = None
    for e in events:
        if e.kind == "prep" and _POWER_ON_KW.search(e.desc or e.text):
            power_on = e.start
            break

    blocks: list[Block] = []
    block_of_activity: dict[int, Block] = {}
    prev_end: Optional[int] = None   # конец последнего созданного блока (плитка R3)

    for ai in activity_idx:
        e = events[ai]
        if e.end is None:
            res.warnings.append(
                f"Строка {e.row}: не указано конечное время (взято время начала): {e.text[:60]}")
        s, en = _ev_start_end(e)

        if e.kind == "named":
            # R5: собственный интервал; если это первая активность дня и есть
            # строка "подача напряжения" раньше — блок начинается с неё
            # (наблюдается 15.10, 20.10: смена считается от подачи напряжения)
            start = s
            if not blocks and power_on is not None and power_on < s:
                start = power_on
            kind = "dangling"
        elif e.kind == "winches":
            # лебёдки: собственный интервал строки
            start = s
            kind = "winches"
        else:
            # shoot
            if not blocks:
                # первый блок дня
                if power_on is not None:
                    start = power_on
                else:
                    # самое раннее непodписанное prep перед activity
                    preps = []
                    for j in range(ai - 1, -1, -1):
                        pe = events[j]
                        if is_activity(pe):
                            break
                        if pe.kind in ("prep", "other"):
                            preps.append(pe.start)
                    start = min(preps) if preps else s
                kind = "program"
            else:
                # R3: плитка — начало = конец предыдущего блока
                start = prev_end if prev_end is not None else s
                if start is not None and start > s and en is not None and start >= en:
                    start = s  # защита от вырожденного блока
                kind = "program"

        if start is not None and en is not None and start > en:
            start = en

        blk = Block(program=e.program, start=start, end=en,
                    minutes=max(0, (en or 0) - (start or 0)),
                    kind=kind, event_rows=[e.row])
        blocks.append(blk)
        block_of_activity[ai] = blk
        if en is not None and (prev_end is None or en > prev_end):
            prev_end = en

    # 2) Раскатка камер (R4)
    for i, e in enumerate(events):
        if e.kind != "rollout":
            continue
        _, rend = _ev_start_end(e)
        prev_act_i = None
        for j in range(i - 1, -1, -1):
            if is_activity(events[j]):
                prev_act_i = j
                break
        if prev_act_i is None:
            res.warnings.append(f"Строка {e.row}: раскатка камер без предыдущей передачи — не учтена")
            continue
        prev_act = events[prev_act_i]
        next_ev = events[i + 1] if i + 1 < len(events) else None
        if next_ev is not None and is_activity(next_ev) and next_ev.program \
                and next_ev.program != prev_act.program:
            continue  # после раскатки — именованная деятельность другой передачи
        target = block_of_activity.get(prev_act_i)
        if target is None:
            res.warnings.append(f"Строка {e.row}: раскатка не приписана (блок передачи не найден)")
            continue
        target.end = max(target.end or 0, rend or 0)
        target.minutes = max(0, target.end - target.start)
        target.event_rows.append(e.row)
        target.notes.append("включена раскатка камер (R4)")

    # 3) Неименованный хвост после последней activity -> последней передаче (R6)
    last_activity_i = None
    for j in range(len(events) - 1, -1, -1):
        if is_activity(events[j]):
            last_activity_i = j
            break
    if last_activity_i is not None:
        last_program = events[last_activity_i].program
        prog_blocks = [b for b in blocks if b.program == last_program]
        if prog_blocks:
            tb = max(prog_blocks, key=lambda b: b.end or 0)
            for j in range(last_activity_i + 1, len(events)):
                e = events[j]
                if e.kind == "rollout" or is_activity(e):
                    continue
                s, en = _ev_start_end(e)
                if s is None:
                    continue
                if en and tb.end is not None and en > tb.end:
                    tb.end = en
                    tb.minutes = max(0, tb.end - tb.start)
                    tb.event_rows.append(e.row)
                    tb.notes.append(f"хвост отнесён к передаче (R6): {e.desc[:40]}")
                else:
                    res.unattributed.append({"row": e.row, "text": e.text, "start": s, "end": en})

    # 4) Слияние блоков одной программы при перекрытии/склейке (R5)
    merged: list[Block] = []
    for b in sorted(blocks, key=lambda x: (x.start or 0, x.program)):
        placed = False
        for mb in merged:
            if mb.program == b.program and mb.start is not None and b.start is not None:
                if b.start <= (mb.end or 0):
                    mb.end = max(mb.end or 0, b.end or 0)
                    mb.minutes = max(0, (mb.end or 0) - mb.start)
                    mb.event_rows = sorted(set(mb.event_rows) | set(b.event_rows))
                    mb.notes.extend(b.notes)
                    placed = True
                    break
        if not placed:
            merged.append(b)
    blocks = merged

    # 5) Итоги по строкам
    for b in blocks:
        res.row_minutes[b.program] = res.row_minutes.get(b.program, 0) + b.minutes
        if b.minutes == 0:
            res.warnings.append(f"Блок {b.program} {b.start}-{b.end}: нулевая длительность")

    # 6) Смена (R7): span по блокам
    starts = [b.start for b in blocks if b.start is not None]
    ends = [b.end for b in blocks if b.end is not None]
    if starts and ends:
        res.shift_minutes = max(ends) - min(starts)
        res.shifts = round(res.shift_minutes / 600, 1)

    # 7) Неприсвоенные события (информационно)
    attributed_rows = set()
    for b in blocks:
        attributed_rows.update(b.event_rows)
    for e in events:
        if e.row in attributed_rows:
            continue
        covered = any(b.start is not None and b.end is not None and b.start <= e.start <= b.end
                      for b in blocks)
        if not covered and e.kind != "rollout":
            res.unattributed.append({"row": e.row, "text": e.text, "start": e.start,
                                     "end": e.end, "kind": e.kind})

    res.blocks = blocks
    return res


def compute_callsheet(cs: CallSheet) -> dict[int, DayResult]:
    """Рассчитывает оба павильона файла."""
    out: dict[int, DayResult] = {}
    if cs.doc_date is None:
        cs.warnings.append("Дата не определена — расчёт невыполним")
        return out
    day_iso = cs.doc_date.isoformat()
    for pav in (1, 2):
        out[pav] = compute_day(cs, pav, day_iso)
    return out


def minutes_to_hm(minutes: Optional[int]) -> str:
    if minutes is None:
        return ""
    return f"{minutes // 60}:{minutes % 60:02d}"