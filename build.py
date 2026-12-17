"""Download the university's semainier and write site/data.json for the LDD1 MPSI groups.

Run hourly by GitHub Actions. The source link comes from the SOURCE_URL secret
(or a local .xlsx path given as the first argument, for testing).
"""
import json, os, sys, urllib.request
from datetime import datetime, timezone
from parse import parse

GROUPS = {"1": "LDD1 MPSI - 1", "2": "LDD1 MPSI - 2"}

if len(sys.argv) > 1:
    data = open(sys.argv[1], "rb").read()
else:
    req = urllib.request.Request(os.environ["SOURCE_URL"], headers={"User-Agent": "edt-mpsi"})
    data = urllib.request.urlopen(req, timeout=60).read()

out = {"updated": datetime.now(timezone.utc).isoformat(timespec="seconds"), "groups": {}}
for key, sheet in GROUPS.items():
    out["groups"][key] = [
        {"s": c.start.isoformat(timespec="minutes"), "e": c.end.isoformat(timespec="minutes"),
         "t": c.title, "r": c.room, "x": c.cancelled}
        for c in parse(data, sheet)
    ]
os.makedirs("site", exist_ok=True)
with open("site/data.json", "w") as f:
    json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
print({k: len(v) for k, v in out["groups"].items()})
