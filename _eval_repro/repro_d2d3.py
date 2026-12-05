# -*- coding: utf-8 -*-
"""Repro D2/D3: empty POST upload, pavilion=abc."""
import json
import urllib.request
import urllib.error

BASE = "http://127.0.0.1:8765"

def probe(desc, req):
    try:
        with urllib.request.urlopen(req, timeout=10) as r:
            body = r.read(200)
            print(f"{desc}: {r.status} {r.headers.get('Content-Type')} body={body[:120]!r}")
    except urllib.error.HTTPError as e:
        body = e.read(200)
        print(f"{desc}: HTTPError {e.code} {e.headers.get('Content-Type')} body={body[:120]!r}")
    except Exception as e:
        print(f"{desc}: EXC {type(e).__name__}: {e}")

# D3 variants
probe("POST /api/upload empty (no data, no ctype)",
      urllib.request.Request(BASE + "/api/upload", data=b"", method="POST"))
probe("POST /api/upload no data arg at all",
      urllib.request.Request(BASE + "/api/upload", method="POST"))
probe("POST /api/upload ctype json empty body",
      urllib.request.Request(BASE + "/api/upload", data=b"", method="POST",
                             headers={"Content-Type": "application/json"}))

# D2
probe("day_detail pavilion=abc",
      urllib.request.Request(BASE + "/api/day_detail?month=2026-10&date=2026-10-01&pavilion=abc"))
req = urllib.request.Request(BASE + "/api/day?month=2026-10&date=2026-10-01&pavilion=abc", method="DELETE")
probe("DELETE /api/day pavilion=abc", req)