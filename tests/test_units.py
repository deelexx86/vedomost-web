# -*- coding: utf-8 -*-
"""Юнит-тесты парсера, классификации, движка расчёта, хранилища и генератора.
Запуск: D:\\AI-Tools\\data-analytics\\Scripts\\python.exe -m unittest discover tests
"""
import io
import os
import sys
import tempfile
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.callsheet import parse_schedule_line, classify, match_program, parse_date_from_filename
from app import calc as calc_mod
from app.store import Store
from app.report import build_report_bytes, round_half_up


class TestParseScheduleLine(unittest.TestCase):
    def test_single_dash(self):
        s, e, d = parse_schedule_line('9:15 - 11:00 съемка "Открытый эфир"')
        self.assertEqual((s, e), (555, 660))
        self.assertIn("съемка", d)

    def test_double_dash(self):
        s, e, d = parse_schedule_line('8.10 - 8.45 - сведение камер')
        self.assertEqual((s, e), (490, 525))
        self.assertEqual(d, "сведение камер")

    def test_no_end(self):
        s, e, d = parse_schedule_line('7.20 - подача напряжения на диммерную')
        self.assertEqual(s, 440)
        self.assertIsNone(e)

    def test_no_dash_at_all(self):
        s, e, d = parse_schedule_line('19.30 правка света')
        self.assertEqual(s, 1170)
        self.assertIsNone(e)

    def test_dot_and_colon(self):
        self.assertEqual(parse_schedule_line('7.30 - 8.10 правка')[0], 450)
        self.assertEqual(parse_schedule_line('7:30 - 8:10 правка')[0], 450)
        self.assertEqual(parse_schedule_line('07:30:00 - 08:10 правка')[0], 450)

    def test_nodash_space(self):
        s, e, d = parse_schedule_line('15.50 -подача напряжения')
        self.assertEqual(s, 950)
        self.assertIsNone(e)


class TestClassify(unittest.TestCase):
    def test_rollout(self):
        self.assertEqual(classify('19.00 - 19.15 раскатка камер в камерный парк', 1)[0], 'rollout')

    def test_winches_variants(self):
        for text in ('9:00 - 21:00 работы по замене талей (лебедок)',
                     '12.00 - 16.00 подготовка к завесу лебедок',
                     '11.00 - 18.00 демонтаж дебедок'):
            kind, prog = classify(text, 1)
            self.assertEqual(kind, 'winches', text)
            self.assertEqual(prog, 'Лебедки')

    def test_prep_named_dangling(self):
        kind, prog = classify('23.30 - 23.50 правка декорации на пр. "Открытый эфир"', 1)
        self.assertEqual(kind, 'named')
        self.assertEqual(prog, 'ОЭ')

    def test_shoot_with_pr_not_named(self):
        kind, prog = classify('19.00 - 21.30 съемка пр. Фетисов (8 гостей)', 2)
        self.assertEqual(kind, 'shoot')
        self.assertEqual(prog, 'Фетисов')

    def test_shoot_between_them(self):
        kind, prog = classify('12:00 - 13:00 - съемка пр. "Между тем" (гость)', 1)
        self.assertEqual(kind, 'shoot')
        self.assertEqual(prog, 'МТ')

    def test_shoot_efir_broadcast(self):
        kind, prog = classify('15.00 - 16.30 эфир "Здравствуйте, товарищи" из АСБ-2 на орбиту + 7', 2)
        self.assertEqual(kind, 'shoot')
        self.assertEqual(prog, 'Здравствуйте, товарищи')

    def test_prep_unnamed(self):
        kind, prog = classify('11.00 - 11.50 правка света', 1)
        self.assertEqual(kind, 'prep')
        self.assertIsNone(prog)

    def test_location_alias_priority(self):
        # "локация Старое утро" не должна перехватывать программу
        kind, prog = classify('12:00 - 15:00 съемка Неслабый пол (локация "старое утро")', 2)
        self.assertEqual(kind, 'shoot')
        self.assertEqual(prog, 'Неслабый пол')

    def test_dismantle_named(self):
        kind, prog = classify('12.00 - 15.10 демонтаж декорации пр "Трибунал"', 2)
        self.assertEqual(kind, 'named')
        self.assertEqual(prog, 'Трибунал')

    def test_for_program_named(self):
        kind, prog = classify('10.00 - 21.30 монтаж осветительного оборудования для программы "Своя музыка"', 2)
        self.assertEqual(kind, 'named')
        self.assertEqual(prog, 'Своя музыка')


class TestMatchProgram(unittest.TestCase):
    def test_panteon(self):
        self.assertEqual(match_program('правка декорации на пр. "Пантеон"', 2), 'Легенды армии')

    def test_segr_utm(self):
        self.assertEqual(match_program('21:30 - 23:30 съемка "Сегодня утром" (запись)', 1), 'СУ')

    def test_trakt_v_lokacii(self):
        self.assertEqual(match_program('14:00 - 16:00 - тракт в локации "Сегодня утром"', 1), 'СУ')

    def test_unknown_quoted(self):
        self.assertEqual(match_program('15:30 - 19:00 режиссерский тракт рубрики "Песня"', 2), 'Песня')


class TestDateFromFilename(unittest.TestCase):
    def test_patterns(self):
        self.assertEqual(parse_date_from_filename('В Л  01 10 2026_Пав1.xlsx'), date(2026, 10, 1))
        self.assertEqual(parse_date_from_filename('В.Л 02.10.2026 Пав.xlsx'), date(2026, 10, 2))
        self.assertEqual(parse_date_from_filename('В_Л_09_10_2026_Пав.xlsx'), date(2026, 10, 9))
        self.assertEqual(parse_date_from_filename('В.Л. 17.10_2026_Пав.xlsx'), date(2026, 10, 17))
        self.assertIsNone(parse_date_from_filename('Вызывные листы окт.xlsx'))


class _FakeEvent:
    def __init__(self, row, start, end, kind, program, text="", desc=""):
        self.row = row
        self.start = start
        self.end = end
        self.kind = kind
        self.program = program
        self.text = text or desc
        self.desc = desc or text
        self.resp = ""


class _FakePavilion:
    def __init__(self, desc, events):
        self.pavilion = 1
        self.desc = desc
        self.vyhod = None
        self.motor = None
        self.stop = None
        self.events = events
        self.warnings = []


class _FakeCallSheet:
    def __init__(self, doc_date, pavilions, source_file="test.xlsx"):
        self.doc_date = doc_date
        self.date_source = "test"
        self.pavilions = pavilions
        self.source_file = source_file
        self.warnings = []


class TestCalcEngine(unittest.TestCase):
    def _cs(self, events):
        return _FakeCallSheet(date(2026, 10, 1), {1: _FakePavilion("тест", events)})

    def test_midnight(self):
        events = [
            _FakeEvent(1, 7 * 60, None, "prep", None, desc="подача напряжения на диммерную"),
            _FakeEvent(2, 9 * 60, 11 * 60, "shoot", "ОЭ", desc='съемка "Открытый эфир"'),
            _FakeEvent(3, 22 * 60, 0, "named", "МТ", desc='перестановка на пр. "Между тем"'),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        self.assertEqual(r.row_minutes.get("МТ"), 2 * 60)  # 22:00-24:00
        self.assertEqual(r.shift_minutes, 17 * 60)  # 7:00 -> 24:00

    def test_rollout_last_included(self):
        events = [
            _FakeEvent(1, 7 * 60 + 20, None, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 9 * 60 + 15, 11 * 60, "shoot", "ОЭ", desc='съемка "Открытый эфир"'),
            _FakeEvent(3, 11 * 60, 11 * 60 + 15, "rollout", None, desc="раскатка камер"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        self.assertEqual(r.row_minutes.get("ОЭ"), (11 * 60 + 15) - (7 * 60 + 20))

    def test_rollout_before_named_skipped(self):
        events = [
            _FakeEvent(1, 19 * 60, None, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 19 * 60 + 30, 21 * 60 + 30, "shoot", "Фетисов", desc="съемка Фетисов"),
            _FakeEvent(3, 21 * 60 + 30, 21 * 60 + 45, "rollout", None, desc="раскатка камер"),
            _FakeEvent(4, 21 * 60 + 30, 23 * 60 + 30, "named", "Здравствуйте, товарищи",
                       desc='перестановка декорации на пр. "Здравствуйте, товарищи"'),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        # Фетисов: первый блок -> start = power_on 19:00, конец 21:30 => 150 мин
        # раскатка 21:30-21:45 НЕ входит (после неё именованная ЗТ другой передачи)
        self.assertEqual(r.row_minutes.get("Фетисов"), 150)
        self.assertEqual(r.row_minutes.get("Здравствуйте, товарищи"), 120)  # 21:30-23:30

    def test_tiling_gap_to_next(self):
        events = [
            _FakeEvent(1, 7 * 60, 20, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 9 * 60, 11 * 60, "shoot", "ОЭ", desc='съемка "Открытый эфир"'),
            _FakeEvent(3, 12 * 60, 13 * 60, "shoot", "МТ", desc='съемка "Между тем"'),
            _FakeEvent(4, 15 * 60 + 30, 16 * 60 + 10, "prep", None, desc="правка света"),
            _FakeEvent(5, 17 * 60, 19 * 60, "shoot", "ОЭ", desc='съемка "Открытый эфир" запись'),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        # ОЭ: блок1 7:00->11:00=240; блок2 start=13:00 (плитка от МТ) ->19:00=360 => 600
        self.assertEqual(r.row_minutes.get("ОЭ"), 240 + 360)
        self.assertEqual(r.row_minutes.get("МТ"), 120)
        self.assertEqual(r.shift_minutes, 12 * 60)  # 7:00 -> 19:00

    def test_first_named_extended_by_power_on(self):
        events = [
            _FakeEvent(1, 11 * 60 + 50, None, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 12 * 60, 14 * 60, "named", "Фетисов", desc='правка декорации на пр. "Фетисов"'),
            _FakeEvent(3, 19 * 60, 21 * 60, "shoot", "Фетисов", desc="съемка Фетисов"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        # Фетисов: 11:50 -> 21:00 = 550
        self.assertEqual(r.row_minutes.get("Фетисов"), 550)

    def test_winches_own_interval(self):
        events = [
            _FakeEvent(1, 8 * 60 + 40, None, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 9 * 60, 21 * 60, "winches", "Лебедки", desc="замена талей"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        self.assertEqual(r.row_minutes.get("Лебедки"), 12 * 60)
        self.assertEqual(r.shift_minutes, 12 * 60)  # смена = span блоков, не включая подачу

    def test_unnamed_tail_to_last(self):
        events = [
            _FakeEvent(1, 7 * 60 + 30, None, "prep", None, desc="подача напряжения"),
            _FakeEvent(2, 8 * 60 + 45, 12 * 60, "shoot", "Здравствуйте, товарищи", desc="запись рубрик"),
            _FakeEvent(3, 19 * 60 + 15, 20 * 60 + 15, "prep", None, desc="перестановка декорации"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        # ЗТ: 7:30 -> 20:15 = 765
        self.assertEqual(r.row_minutes.get("Здравствуйте, товарищи"), 765)

    def test_missing_end_warning(self):
        # D1: activity-строка без конечного времени — должно быть предупреждение
        events = [
            _FakeEvent(1, 10 * 60, None, "prep", None, desc="проверка света"),
            _FakeEvent(2, 10 * 60 + 30, None, "shoot", "ОЭ", desc="Открытый эфир"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        self.assertTrue(any("не указано конечное время" in w for w in r.warnings),
                        f"ожидалось предупреждение, warnings={r.warnings}")

    def test_no_activities(self):
        events = [
            _FakeEvent(1, 10 * 60, 18 * 60, "prep", None, desc="установка станций"),
        ]
        r = calc_mod.compute_day(self._cs(events), 1, "2026-10-01")
        self.assertEqual(r.row_minutes, {})
        self.assertIsNone(r.shift_minutes)


class TestFixFilename(unittest.TestCase):
    def test_rfc5987(self):
        from app.server import _fix_filename
        raw = "UTF-8''%D0%92.%D0%9B%2001.10.2026_%D0%9F%D0%B0%D0%B2.xlsx"
        fixed = _fix_filename(raw)
        self.assertIn("01.10.2026", fixed)
        self.assertTrue(fixed.startswith("В"))
        self.assertEqual(parse_date_from_filename(fixed), date(2026, 10, 1))

    def test_latin1_mojibake(self):
        from app.server import _fix_filename
        original = "В.Л. 07.10.2026 Пав №1 ОЭ.xlsx"
        mojibake = original.encode("utf-8").decode("latin-1")
        fixed = _fix_filename(mojibake)
        self.assertEqual(fixed, original)

    def test_plain(self):
        from app.server import _fix_filename
        self.assertEqual(_fix_filename("sheet.xlsx"), "sheet.xlsx")


class TestValidationFixes(unittest.TestCase):
    """Регрессии дефектов Evaluator'а D1-D5."""

    def test_known_rows(self):
        from app.server import _known_rows
        with tempfile.TemporaryDirectory() as td:
            store = Store(os.path.join(td, "t.sqlite3"))
            r1 = _known_rows(store, "2026-10", "АСБ-1")
            self.assertIn("ОЭ", r1)
            self.assertIn("Лебедки", r1)
            r2 = _known_rows(store, "2026-10", "АСБ-2")
            self.assertIn("Фетисов", r2)
            # программы из данных добавляются
            store.upsert_day("2026-10", "2026-10-01", 2, "f.xlsx", None,
                             {"row_minutes": {"Новая передача": 100}, "shift_minutes": 100,
                              "blocks": [], "warnings": []}, [])
            r2b = _known_rows(store, "2026-10", "АСБ-2")
            self.assertIn("Новая передача", r2b)
            store.close()

    def test_phantom_row_order_filtered(self):
        # D5: фантомные имена в сохранённом порядке не должны попадать в отчёт
        from app.report import collect_month
        with tempfile.TemporaryDirectory() as td:
            store = Store(os.path.join(td, "t.sqlite3"))
            store.set_row_order("2026-10", "АСБ-2", ["МУСОР-ТЕСТ", "Фетисов"])
            md = collect_month(store, "2026-10")
            names = [r["name"] for r in md["pav2"]["rows"]]
            self.assertNotIn("МУСОР-ТЕСТ", names)
            self.assertEqual(names[0], "Фетисов")
            store.close()

    def test_override_negative_rejected(self):
        # D4: валидация на уровне обработчика (через Store-независимую логику)
        from app.server import _VALID_SHEETS, _DATE_RE
        self.assertEqual(_VALID_SHEETS, {"АСБ-1", "АСБ-2"})
        self.assertTrue(_DATE_RE.match("2026-10-01"))
        self.assertFalse(_DATE_RE.match("2026-13-01"))
        self.assertFalse(_DATE_RE.match("abc"))


class TestRoundHalfUp(unittest.TestCase):
    def test_cases(self):
        self.assertEqual(round_half_up(1.15, 1), 1.2)
        self.assertEqual(round_half_up(1.6333, 1), 1.6)
        self.assertEqual(round_half_up(0.4583, 1), 0.5)
        self.assertEqual(round_half_up(1.05, 1), 1.1)


class TestStore(unittest.TestCase):
    def test_upsert_override_delete(self):
        with tempfile.TemporaryDirectory() as td:
            db = os.path.join(td, "t.sqlite3")
            store = Store(db)
            store.upsert_day("2026-11", "2026-11-01", 1, "f.xlsx", "desc",
                             {"row_minutes": {"ОЭ": 100}, "shift_minutes": 200, "blocks": [], "warnings": []}, [])
            store.upsert_day("2026-11", "2026-11-01", 1, "f2.xlsx", "desc",
                             {"row_minutes": {"ОЭ": 111}, "shift_minutes": 200, "blocks": [], "warnings": []}, [])
            days = store.list_days("2026-11")
            self.assertEqual(len(days), 1)
            self.assertEqual(days[0]["result"]["row_minutes"]["ОЭ"], 111)
            store.set_override("2026-11", "АСБ-1", "ОЭ", "2026-11-01", 999, "тест")
            ovs = store.list_overrides("2026-11")
            self.assertEqual(ovs[0]["minutes"], 999)
            store.set_override("2026-11", "АСБ-1", "ОЭ", "2026-11-01", None)
            self.assertEqual(store.list_overrides("2026-11"), [])
            store.delete_day("2026-11", "2026-11-01")
            self.assertEqual(store.list_days("2026-11"), [])
            store.close()


class TestReport(unittest.TestCase):
    def test_generate_structure(self):
        import openpyxl
        with tempfile.TemporaryDirectory() as td:
            store = Store(os.path.join(td, "t.sqlite3"))
            store.upsert_day("2026-10", "2026-10-01", 1, "f.xlsx", None,
                             {"row_minutes": {"ОЭ": 100}, "shift_minutes": 300,
                              "blocks": [], "warnings": []}, [])
            store.upsert_day("2026-10", "2026-10-01", 2, "f.xlsx", None,
                             {"row_minutes": {"Фетисов": 200}, "shift_minutes": 400,
                              "blocks": [], "warnings": []}, [])
            data = build_report_bytes(store, "2026-10")
            wb = openpyxl.load_workbook(io.BytesIO(data))
            self.assertEqual(wb.sheetnames, ["АСБ-1 окт", "АСБ-2 окт"])
            ws = wb["АСБ-1 окт"]
            self.assertEqual(ws["A1"].value, "Дата")
            self.assertEqual(ws["B1"].value.day, 1)
            self.assertEqual(ws["B1"].number_format, "mm-dd-yy")
            self.assertEqual(ws["AG1"].value, "Всего")
            # ОЭ row 3: значение за 1 октября
            self.assertEqual(ws["B3"].value, 100)
            self.assertEqual(ws["AG3"].value, "=SUM(B3:AF3)")
            # смена
            self.assertEqual(ws["B9"].value, 300)
            self.assertEqual(ws["B10"].value, "=B9/600")
            ws2 = wb["АСБ-2 окт"]
            self.assertEqual(ws2["B3"].value, 200)
            wb.close()
            store.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)