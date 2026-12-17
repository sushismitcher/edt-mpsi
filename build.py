"""Download the university's semainiers and write site/data.json for the LDD1 MPSI groups.

Run hourly by GitHub Actions. Each semester is its own spreadsheet; their links are the
SOURCE_URL (S1) and SOURCE_URL_S2 secrets. Tab names differ between files ("LDD1 MPSI - 1"
vs "LDD1 MPSI-1"), so tabs are matched with spaces ignored. Each file covers its
semester only: it stops at the Monday of the next file's first week. Local test: python build.py s1.xlsx s2.xlsx
"""
import json, os, re, sys, urllib.request, zipfile, io
from datetime import datetime, timedelta, timezone
from parse import parse

GROUPS = {"1": "LDD1MPSI-1", "2": "LDD1MPSI-2"}


def tabs(xlsx):
    with zipfile.ZipFile(io.BytesIO(xlsx)) as z:
        return re.findall(r'<sheet [^>]*name="([^"]+)"', z.read("xl/workbook.xml").decode())


def get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "edt-mpsi"})
    return urllib.request.urlopen(req, timeout=60).read()


if len(sys.argv) > 1:
    files = [open(p, "rb").read() for p in sys.argv[1:]]
else:
    files = [get(os.environ[k]) for k in ("SOURCE_URL", "SOURCE_URL_S2") if os.environ.get(k)]

out = {"updated": datetime.now(timezone.utc).isoformat(timespec="seconds"), "groups": {}}
for key, want in GROUPS.items():
    seen = {}
    # Files are in semester order. Each file only counts until the next one starts: S1's
    # sheet runs into January with leftover text, S2's first week is the real one.
    per_file = []
    for data in files:
        sheet = next((t for t in tabs(data) if t.replace(" ", "") == want), None)
        per_file.append(parse(data, sheet) if sheet else [])
    for i, classes in enumerate(per_file):
        later = [c.start.date() for f in per_file[i + 1:] for c in f]
        cutoff = min(later) if later else None
        if cutoff:  # back to that week's Monday
            cutoff -= timedelta(days=cutoff.weekday())
        for c in classes:
            if cutoff and c.start.date() >= cutoff:
                continue
            seen[(c.start, c.title)] = {
                "s": c.start.isoformat(timespec="minutes"), "e": c.end.isoformat(timespec="minutes"),
                "t": c.title, "r": c.room, "x": c.cancelled, "f": c.fill}
    out["groups"][key] = [seen[k] for k in sorted(seen)]
os.makedirs("site", exist_ok=True)
with open("site/data.json", "w") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
print({k: len(v) for k, v in out["groups"].items()})
