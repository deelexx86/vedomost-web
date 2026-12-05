# -*- coding: utf-8 -*-
"""
Веб-приложение «Ведомость вызывных листов»: локальный сервер на tornado.

API:
  GET  /                     — UI
  GET  /static/*             — статика
  GET  /api/months           — список месяцев с количеством дней
  GET  /api/month?key=...    — структурированные данные месяца (для UI и предпросмотра)
  POST /api/upload           — загрузка одного/нескольких xlsx (multipart, поле "files")
  GET  /api/day_detail       — детали дня (события/блоки) для проверки
  DELETE /api/day            — удалить день/павильон из накопленных
  POST /api/override         — ручная корректировка ячейки (minutes=null — сброс)
  POST /api/row_order        — порядок строк листа АСБ-2
  GET  /api/download?key=... — скачать ведомость xlsx за месяц

Данные обрабатываются только локально; внешние сетевые запросы отсутствуют.
"""
from __future__ import annotations

import json
import os
import re
import tempfile
from datetime import datetime
from typing import Optional
from urllib.parse import unquote

import tornado.web
import tornado.ioloop

from .callsheet import parse_callsheet
from .calc import compute_callsheet
from .store import Store
from .report import collect_month, build_report_bytes, month_key, month_label

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
DATA_DIR = os.path.join(os.path.dirname(BASE_DIR), "data")


def _fix_filename(name: str) -> str:
    """
    Чинит имя файла из multipart:
    1) RFC 5987/2231: "UTF-8''%D0%92..." -> раскодировать percent-encoding;
    2) mojibake: UTF-8 байты, прочитанные как latin-1 -> обратно.
    """
    # RFC 5987: UTF-8''<percent-encoded>
    m = re.match(r"^(?:UTF-8|utf-8)?''(.+)$", name)
    if m:
        from urllib.parse import unquote
        name = unquote(m.group(1))
        return name
    # обычный percent-encoding (редко)
    if "%" in name and re.search(r"%[0-9A-Fa-f]{2}", name):
        from urllib.parse import unquote
        decoded = unquote(name)
        if decoded != name:
            name = decoded
    # mojibake latin-1 -> utf-8
    try:
        fixed = name.encode("latin-1").decode("utf-8")
        if sum("\u0400" <= ch <= "\u04FF" for ch in fixed) > \
           sum("\u0400" <= ch <= "\u04FF" for ch in name):
            return fixed
    except (UnicodeEncodeError, UnicodeDecodeError):
        pass
    return name


class BaseHandler(tornado.web.RequestHandler):
    def set_default_headers(self):
        self.set_header("Cache-Control", "no-store")

    def write_json(self, obj, status=200):
        self.set_status(status)
        self.set_header("Content-Type", "application/json; charset=utf-8")
        self.write(json.dumps(obj, ensure_ascii=False, default=str))

    def send_error(self, status_code=500, **kwargs):
        # Контракт API: ошибки на /api/* — всегда JSON, не HTML
        if self.request.path.startswith("/api/"):
            try:
                reason = None
                exc = kwargs.get("exc_info")
                if exc and len(exc) > 1 and isinstance(exc[1], tornado.web.HTTPError):
                    reason = exc[1].log_message or None
                if not reason:
                    reason = self._reason or "error"
                self.clear()
                self.set_status(status_code, reason=reason)
                self.set_header("Content-Type", "application/json; charset=utf-8")
                self.set_header("Cache-Control", "no-store")
                self.finish(json.dumps({"error": f"HTTP {status_code}: {reason}"},
                                       ensure_ascii=False))
                return
            except Exception:
                pass
        return super().send_error(status_code, **kwargs)


def _get_int_arg(handler: tornado.web.RequestHandler, name: str, default=None):
    """Целочисленный query-аргумент с внятной 400-ошибкой вместо 500."""
    raw = handler.get_argument(name, None)
    if raw is None:
        return default
    try:
        return int(raw)
    except (TypeError, ValueError):
        raise tornado.web.HTTPError(400, f"аргумент {name} должен быть целым числом")


class MainHandler(BaseHandler):
    def get(self):
        self.redirect("/static/index.html")


class MonthsHandler(BaseHandler):
    def get(self):
        months = self.application.store.list_months()
        self.write_json({"months": months,
                         "current_default": month_key(datetime.now().date())})


class MonthHandler(BaseHandler):
    def get(self):
        key = self.get_argument("key", None)
        if not key or not re.fullmatch(r"\d{4}-\d{2}", key):
            self.write_json({"error": "неверный ключ месяца (ожидается YYYY-MM)"}, 400)
            return
        md = collect_month(self.application.store, key)
        md["history"] = self.application.store.list_history(key, 100)
        md["overrides"] = self.application.store.list_overrides(key)
        self.write_json(md)


class UploadHandler(BaseHandler):
    async def post(self):
        results = []
        files = self.request.files.get("files", [])
        if not files:
            self.write_json({"error": "файлы не получены"}, 400)
            return
        tmpdir = tempfile.mkdtemp(prefix="vedomost_upload_")
        try:
            for spec in files:
                raw_name = spec.get("filename") or "file.xlsx"
                name = _fix_filename(os.path.basename(raw_name))
                body = spec.get("body", b"")
                item = {"file": name, "ok": False}
                tmp_path = os.path.join(tmpdir, name[:120] or "file.xlsx")
                try:
                    with open(tmp_path, "wb") as f:
                        f.write(body)
                    cs = parse_callsheet(tmp_path)
                    if cs.doc_date is None:
                        item["error"] = "Не определена дата (проверьте имя файла)"
                        item["warnings"] = cs.warnings
                        results.append(item)
                        continue
                    month = month_key(cs.doc_date)
                    res = compute_callsheet(cs)
                    saved = []
                    for pav, r in res.items():
                        pd = cs.pavilions.get(pav)
                        events = [e.to_dict() for e in (pd.events if pd else [])]
                        self.application.store.upsert_day(
                            month, cs.doc_date.isoformat(), pav, name,
                            pd.desc if pd else None, r.to_dict(), events)
                        saved.append({
                            "pavilion": pav,
                            "row_minutes": r.row_minutes,
                            "shift_minutes": r.shift_minutes,
                            "blocks": [b.to_dict() for b in r.blocks],
                            "warnings": r.warnings,
                        })
                    item.update({
                        "ok": True, "month": month, "date": cs.doc_date.isoformat(),
                        "date_source": cs.date_source, "pavilions": saved,
                        "warnings": cs.warnings,
                    })
                except Exception as e:
                    item["error"] = f"{type(e).__name__}: {e}"
                finally:
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
                results.append(item)
        finally:
            try:
                os.rmdir(tmpdir)
            except OSError:
                pass
        self.write_json({"results": results})


class DayDetailHandler(BaseHandler):
    def get(self):
        month = self.get_argument("month", "")
        day = self.get_argument("date", "")
        pav = _get_int_arg(self, "pavilion", 1)
        rec = self.application.store.get_day(month, day, pav)
        if rec is None:
            self.write_json({"error": "день не найден"}, 404)
            return
        self.write_json(rec)


class DayDeleteHandler(BaseHandler):
    async def delete(self):
        month = self.get_argument("month", "")
        day = self.get_argument("date", "")
        pav = _get_int_arg(self, "pavilion", None)
        self.application.store.delete_day(month, day, pav)
        self.write_json({"ok": True})


def _known_rows(store: Store, month: str, sheet: str) -> set:
    """Известные имена строк ведомости для месяца (валидация override/row_order)."""
    from .callsheet import PAV1_CATEGORIES, PAV2_PROGRAMS_DEFAULT
    if sheet == "АСБ-1":
        return set(PAV1_CATEGORIES)
    rows = set(PAV2_PROGRAMS_DEFAULT)
    for rec in store.list_days(month):
        if rec.get("result"):
            rows.update((rec["result"].get("row_minutes") or {}).keys())
    return rows


_VALID_SHEETS = {"АСБ-1", "АСБ-2"}
_DATE_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$")


class OverrideHandler(BaseHandler):
    async def post(self):
        try:
            payload = json.loads(self.request.body.decode("utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            self.write_json({"error": "неверный JSON"}, 400)
            return
        month = payload.get("month")
        sheet = payload.get("sheet")          # 'АСБ-1' / 'АСБ-2'
        row = payload.get("row")              # имя строки или '__shift__'
        day = payload.get("date")             # 'YYYY-MM-DD'
        minutes = payload.get("minutes")      # int или null (сброс)
        note = payload.get("note", "")
        if not (month and sheet and row and day):
            self.write_json({"error": "не хватает полей (month, sheet, row, date)"}, 400)
            return
        if sheet not in _VALID_SHEETS:
            self.write_json({"error": f"sheet должен быть одним из {sorted(_VALID_SHEETS)}"}, 400)
            return
        if not (isinstance(day, str) and _DATE_RE.match(day)) or not day.startswith(month + "-"):
            self.write_json({"error": "date должен быть днём месяца в формате YYYY-MM-DD"}, 400)
            return
        if row != "__shift__" and row not in _known_rows(self.application.store, month, sheet):
            self.write_json({"error": f"неизвестная строка '{row}' для листа {sheet}"}, 400)
            return
        if minutes is not None:
            try:
                minutes = int(minutes)
            except (TypeError, ValueError):
                self.write_json({"error": "minutes должно быть целым числом или null"}, 400)
                return
            if minutes < 0 or minutes > 100000:
                self.write_json({"error": "minutes должно быть от 0 до 100000"}, 400)
                return
        self.application.store.set_override(month, sheet, row, day, minutes, note)
        self.write_json({"ok": True})


class RowOrderHandler(BaseHandler):
    async def post(self):
        try:
            payload = json.loads(self.request.body.decode("utf-8"))
        except (json.JSONDecodeError, UnicodeDecodeError):
            self.write_json({"error": "неверный JSON"}, 400)
            return
        month = payload.get("month")
        sheet = payload.get("sheet", "АСБ-2")
        names = payload.get("names") or []
        if not month or not isinstance(names, list):
            self.write_json({"error": "неверные параметры"}, 400)
            return
        if sheet not in _VALID_SHEETS:
            self.write_json({"error": f"sheet должен быть одним из {sorted(_VALID_SHEETS)}"}, 400)
            return
        names = [str(n) for n in names]
        known = _known_rows(self.application.store, month, sheet)
        unknown = [n for n in names if n not in known]
        if unknown:
            self.write_json({"error": f"неизвестные строки: {unknown[:5]}"}, 400)
            return
        if len(set(names)) != len(names):
            self.write_json({"error": "дубликаты имён строк"}, 400)
            return
        self.application.store.set_row_order(month, sheet, names)
        self.write_json({"ok": True})


class DownloadHandler(BaseHandler):
    def get(self):
        key = self.get_argument("key", "")
        if not key or not re.fullmatch(r"\d{4}-\d{2}", key):
            self.write_json({"error": "неверный ключ месяца"}, 400)
            return
        try:
            data = build_report_bytes(self.application.store, key)
        except Exception as e:
            self.write_json({"error": f"ошибка генерации: {e}"}, 500)
            return
        from .report import month_abbr
        from urllib.parse import quote
        fname = f"Вызывные листы {month_abbr(key)}.xlsx"
        self.set_header("Content-Type",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.set_header("Content-Disposition",
                        f"attachment; filename=\"vedomost_{key}.xlsx\"; filename*=UTF-8''{quote(fname)}")
        self.write(data)


class NoCacheStaticHandler(tornado.web.StaticFileHandler):
    """Статика без кэширования: UI обновляется сразу после правок, без Ctrl+F5."""

    def set_extra_headers(self, path):
        self.set_header("Cache-Control", "no-store")


def make_app(data_path: Optional[str] = None) -> tornado.web.Application:
    if data_path is None:
        data_path = os.environ.get(
            "VEDOMOST_DB", os.path.join(DATA_DIR, "vedomost.sqlite3"))
    store = Store(data_path)
    app = tornado.web.Application([
        (r"/", MainHandler),
        (r"/static/(.*)", NoCacheStaticHandler, {"path": STATIC_DIR}),
        (r"/api/months", MonthsHandler),
        (r"/api/month", MonthHandler),
        (r"/api/upload", UploadHandler),
        (r"/api/day_detail", DayDetailHandler),
        (r"/api/day", DayDeleteHandler),
        (r"/api/override", OverrideHandler),
        (r"/api/row_order", RowOrderHandler),
        (r"/api/download", DownloadHandler),
    ], debug=False)
    app.store = store
    return app