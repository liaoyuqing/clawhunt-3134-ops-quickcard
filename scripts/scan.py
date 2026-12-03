# -*- coding: utf-8 -*-
import os, re
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEXT_EXT = {".md", ".py", ".txt", ".log", ".json"}
FORBIDDEN = ["占位", "placeholder", "lorem ipsum", "xxxx", "TODO", "待定"]
SECRET_PATTERNS = [
    (r"localhost", "localhost"),
    (r"127\.0\.0\.1", "127.0.0.1"),
    (r"(?<![\d.])(?:\d{1,3}\.){3}\d{1,3}(?![\d.])", "bare IPv4"),
    (r"\b[0-9a-f]{40}\b", "40-hex sha"),
    (r"cph_", "cph_ prefix"),
    (r"ghp_", "ghp_ prefix"),
    (r"gho_", "gho_ prefix"),
    (r"sk-", "sk- prefix"),
    (r"AKIA", "AKIA prefix"),
]
hits = []
total_files = 0
for dirpath, dirs, files in os.walk(ROOT):
    for fn in files:
        ext = os.path.splitext(fn)[1].lower()
        if ext not in TEXT_EXT:
            continue
        p = os.path.join(dirpath, fn)
        rel = os.path.relpath(p, ROOT)
        if fn == "scan.py":
            continue
        total_files += 1
        try:
            data = open(p, encoding="utf-8", errors="ignore").read()
        except Exception:
            continue
        for w in FORBIDDEN:
            n = data.lower().count(w.lower())
            if n:
                hits.append((rel, "FORBIDDEN:" + w, n))
        for pat, label in SECRET_PATTERNS:
            for m in re.finditer(pat, data):
                hits.append((rel, "SECRET:" + label, m.group(0)))
print("scanned_files:", total_files)
if not hits:
    print("scan_hits: 0")
    print("SCAN_OK")
else:
    for h in hits:
        print("HIT", h)
    print("scan_hits:", len(hits))
    print("SCAN_FAIL")
