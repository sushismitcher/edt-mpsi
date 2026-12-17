"""Download the university's semainiers and write site/data.json for the LDD1 MPSI groups.

Run hourly by GitHub Actions. Each semester is its own spreadsheet; their links are the
SOURCE_URL (S1) and SOURCE_URL_S2 secrets. Tab names differ between files ("LDD1 MPSI - 1"
vs "LDD1 MPSI-1"), so tabs are matched with spaces ignored. Classes from both files are
merged; the same class in both is kept once. Local test: python build.py s1.xlsx s2.xlsx
"""
import json, os, re, sys, urllib.request, zipfile, io
from datetime import datetime, timezone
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
    for data in files:
        sheet = next((t for t in tabs(data) if t.replace(" ", "") == want), None)
        if sheet is None:
            print(f"warning: no tab like {want!r} in one file", file=sys.stderr)
            continue
        for c in parse(data, sheet):
            seen[(c.start, c.title)] = {
                "s": c.start.isoformat(timespec="minutes"), "e": c.end.isoformat(timespec="minutes"),
                "t": c.title, "r": c.room, "x": c.cancelled}
    out["groups"][key] = [seen[k] for k in sorted(seen)]
os.makedirs("site", exist_ok=True)
with open("site/data.json", "w") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
print({k: len(v) for k, v in out["groups"].items()})
