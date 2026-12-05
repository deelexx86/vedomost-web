# -*- coding: utf-8 -*-
"""Smoke-тест HTTP API приложения (stdlib urllib + ручной multipart)."""
import json
import os
import sys
import time
import urllib.request
import urllib.error
import mimetypes
import glob
import uuid

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PORT = 8765
BASE_URL = f"http://127.0.0.1:{PORT}"


def get(path):
    req = urllib.request.Request(BASE_URL + path)
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.status, r.read()


def post_json(path, payload):
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(BASE_URL + path, data=data,
                                 headers={"Content-Type": "application/json"}, method="POST")
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.status, json.loads(r.read().decode("utf-8"))


def delete(path):
    req = urllib.request.Request(BASE_URL + path, method="DELETE")
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.status, json.loads(r.read().decode("utf-8"))


def post_multipart(path, filepaths, field="files"):
    boundary = uuid.uuid4().hex
    body = b""
    for fp in filepaths:
        with open(fp, "rb") as f:
            content = f.read()
        fname = os.path.basename(fp)
        body += f"--{boundary}\r\n".encode()
        body += f'Content-Disposition: form-data; name="{field}"; filename="{fname}"\r\n'.encode("utf-8")
        body += b"Content-Type: application/octet-stream\r\n\r\n"
        body += content + b"\r\n"
    body += f"--{boundary}--\r\n".encode()
    req = urllib.request.Request(BASE_URL + path, data=body, method="POST",
                                 headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
    with urllib.request.urlopen(req, timeout=120) as r:
        return r.status, json.loads(r.read().decode("utf-8"))


def main():
    ok = 0
    # 0. сервер жив?
    for _ in range(30):
        try:
            s, b = get("/api/months")
            break
        except urllib.error.URLError:
            time.sleep(0.5)
    else:
        print("FAIL: сервер не отвечает")
        sys.exit(1)
    months = json.loads(b.decode("utf-8"))
    print("0. /api/months:", months)
    ok += 1

    # 1. загрузка 3 файлов (один вызов)
    files = sorted(glob.glob(os.path.join(BASE, "*.xlsx")))
    files = [f for f in files if "Вызывные листы окт" not in f]
    sample = [f for f in files if any(d in os.path.basename(f) for d in ("01 10 2026", "04.10", "05.10"))]
    assert len(sample) == 3, sample
    s, res = post_multipart("/api/upload", sample)
    assert s == 200, s
    for r in res["results"]:
        assert r["ok"], r
        print(f"1. upload {r['file'][:50]}: date={r['date']} pavs="
              f"{[(p['pavilion'], p['row_minutes'], p['shift_minutes']) for p in r['pavilions']]}")
    ok += 1

    # 2. повторная загрузка того же файла (upsert, без дублей)
    s, res2 = post_multipart("/api/upload", [sample[0]])
    assert s == 200 and res2["results"][0]["ok"]
    s, m = get("/api/month?key=2026-10")
    md = json.loads(m.decode("utf-8"))
    days_p1 = [d for d in md["files"] if d["pavilion"] == 1]
    print(f"2. после повторной загрузки: записей pav1 за 01.10 = "
          f"{len([d for d in md['files'] if d['date']=='2026-10-01' and d['pavilion']==1])}")
    ok += 1

    # 3. данные месяца: строки/значения
    p1 = md["pav1"]
    oe = next(r for r in p1["rows"] if r["name"] == "ОЭ")
    print(f"3. ОЭ за 04.10 = {oe['values'].get('2026-10-04')} (ожидается 20)")
    assert oe["values"].get("2026-10-04") == 20
    su = next(r for r in p1["rows"] if r["name"] == "СУ")
    print(f"   СУ за 05.10 = {su['values'].get('2026-10-05')} (ожидается 270)")
    assert su["values"].get("2026-10-05") == 270
    ok += 1

    # 4. override + сброс
    s, res = post_json("/api/override", {"month": "2026-10", "sheet": "АСБ-1", "row": "ОЭ",
                                         "date": "2026-10-04", "minutes": 25, "note": "тест"})
    assert s == 200 and res["ok"]
    s, m = get("/api/month?key=2026-10")
    md2 = json.loads(m.decode("utf-8"))
    oe2 = next(r for r in md2["pav1"]["rows"] if r["name"] == "ОЭ")
    print(f"4. override ОЭ 04.10 -> {oe2['values'].get('2026-10-04')} manual={oe2['manual'].get('2026-10-04')} (ожидается 25 True)")
    assert oe2["values"].get("2026-10-04") == 25 and oe2["manual"].get("2026-10-04") is True
    # сброс
    s, res = post_json("/api/override", {"month": "2026-10", "sheet": "АСБ-1", "row": "ОЭ",
                                         "date": "2026-10-04", "minutes": None})
    s, m = get("/api/month?key=2026-10")
    md3 = json.loads(m.decode("utf-8"))
    oe3 = next(r for r in md3["pav1"]["rows"] if r["name"] == "ОЭ")
    print(f"   сброс -> {oe3['values'].get('2026-10-04')} manual={oe3['manual'].get('2026-10-04')} (ожидается 20 False)")
    assert oe3["values"].get("2026-10-04") == 20 and not oe3["manual"].get("2026-10-04")
    ok += 1

    # 5. download xlsx
    s, b = get("/api/download?key=2026-10")
    assert s == 200 and b[:2] == b"PK", (s, b[:8])
    print(f"5. /api/download: {len(b)} байт, zip-signature OK")
    ok += 1

    # 6. day_detail
    s, b = get("/api/day_detail?month=2026-10&date=2026-10-05&pavilion=1")
    det = json.loads(b.decode("utf-8"))
    print(f"6. day_detail 05.10 pav1: blocks={len(det['result']['blocks'])}, events={len(det['events'])}")
    assert len(det["result"]["blocks"]) >= 4
    ok += 1

    # 7. row_order
    names = ["Фетисов", "Здравствуйте, товарищи"]
    s, res = post_json("/api/row_order", {"month": "2026-10", "sheet": "АСБ-2", "names": names})
    assert s == 200 and res["ok"]
    s, m = get("/api/month?key=2026-10")
    md4 = json.loads(m.decode("utf-8"))
    first2 = [r["name"] for r in md4["pav2"]["rows"][:2]]
    print(f"7. row_order: первые 2 строки АСБ-2 = {first2}")
    assert first2 == names
    ok += 1

    # 8. delete day
    s, res = delete("/api/day?month=2026-10&date=2026-10-04&pavilion=1")
    assert s == 200 and res["ok"]
    s, m = get("/api/month?key=2026-10")
    md5 = json.loads(m.decode("utf-8"))
    has4 = any(f["date"] == "2026-10-04" and f["pavilion"] == 1 for f in md5["files"])
    print(f"8. delete 04.10 pav1: ещё присутствует={has4} (ожидается False)")
    assert not has4
    ok += 1

    # 9. негативные пробы (регрессии D2/D4/D5)
    def expect_400(desc, fn):
        nonlocal ok
        try:
            fn()
            print(f"9. FAIL {desc}: ожидался 400, получен успех")
            sys.exit(1)
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")
            is_json = "json" in (e.headers.get("Content-Type") or "")
            if e.code == 400 and is_json:
                ok += 1
                print(f"9. OK {desc}: 400 JSON {body[:80]}")
            else:
                print(f"9. FAIL {desc}: code={e.code} ctype={e.headers.get('Content-Type')} body={body[:80]}")
                sys.exit(1)

    expect_400("day_detail pavilion=abc",
               lambda: get("/api/day_detail?month=2026-10&date=2026-10-01&pavilion=abc"))
    expect_400("DELETE day pavilion=abc",
               lambda: delete("/api/day?month=2026-10&date=2026-10-01&pavilion=abc"))
    expect_400("override minutes=-30",
               lambda: post_json("/api/override", {"month": "2026-10", "sheet": "АСБ-1", "row": "МТ",
                                                   "date": "2026-10-01", "minutes": -30}))
    expect_400("override row=МУСОР",
               lambda: post_json("/api/override", {"month": "2026-10", "sheet": "АСБ-1", "row": "МУСОР",
                                                   "date": "2026-10-01", "minutes": 30}))
    expect_400("override sheet=ФУТБОЛ",
               lambda: post_json("/api/override", {"month": "2026-10", "sheet": "ФУТБОЛ", "row": "МТ",
                                                   "date": "2026-10-01", "minutes": 30}))
    expect_400("row_order names=[МУСОР-ТЕСТ]",
               lambda: post_json("/api/row_order", {"month": "2026-10", "sheet": "АСБ-2",
                                                    "names": ["Фетисов", "МУСОР-ТЕСТ"]}))
    print(f"9. негативные пробы: все 400 JSON")

    # 10. index.html и статика
    s, b = get("/static/index.html")
    assert s == 200 and "Ведомость".encode("utf-8") in b
    s, b = get("/static/app.js")
    assert s == 200
    s, b = get("/static/style.css")
    assert s == 200
    print("10. статика (index.html, app.js, style.css): OK")
    ok += 1

    print(f"\nSMOKE TEST: пройдено шагов: {ok}")


if __name__ == "__main__":
    main()