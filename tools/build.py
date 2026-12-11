#!/usr/bin/env python3
"""Build the site data from PDE's Professional Personnel Individual Staff Report.

Usage: python3 tools/build.py REPORT.xlsx
Source: https://www.pa.gov/agencies/education/data-and-reporting/school-staff/professional-and-support-personnel
Writes data/summary.json (per county and per district), data/county/<COUNTY>.json (staff lists) and
data/search.json (name, county, district for statewide search). Needs openpyxl.

One row per person: PDE lists a person once per assignment, so only the primary assignment is kept.
Averages use full-time staff only. Race, gender and PDE's ID number are not published here.
"""
import json, re, statistics, sys
from collections import defaultdict
from pathlib import Path
import openpyxl

src = sys.argv[1]
out = Path(__file__).resolve().parent.parent / "data"
(out / "county").mkdir(parents=True, exist_ok=True)

ws = openpyxl.load_workbook(src, read_only=True).worksheets[0]
rows = ws.iter_rows(values_only=True)
head = [str(h).strip() for h in next(rows)]
ix = {h: i for i, h in enumerate(head)}
need = ["SY", "Staff Snapshot Date", "Last Name", "First Name", "Middle Name", "Suffix", "Annual Salary",
        "Degree Description", "Years In ED", "Years In LEA", "LEAName", "LEAType Description", "LEACounty",
        "School", "FT/PT", "Primary Assignment", "Position Description", "Category Description", "FTE%"]
missing = [n for n in need if n not in ix]
assert not missing, f"columns missing: {missing}"

def v(r, k):
    x = r[ix[k]]
    return x.strip() if isinstance(x, str) else x

def title(s):
    return " ".join(w.capitalize() if not re.fullmatch(r"[IVX]+|II|III|IV", w) else w for w in str(s or "").split())

people = defaultdict(list)
year = snap = None
for r in rows:
    if v(r, "Primary Assignment") != "Yes":
        continue
    year, snap = v(r, "SY"), str(v(r, "Staff Snapshot Date"))[:10]
    county = title(v(r, "LEACounty")).replace("Mckean", "McKean")
    if not county:
        continue
    name = " ".join(p for p in [title(v(r, "First Name")), (title(v(r, "Middle Name"))[:1] + ".") if v(r, "Middle Name") else "",
                                title(v(r, "Last Name")), v(r, "Suffix") or ""] if p)
    sal = v(r, "Annual Salary")
    people[county].append({
        "n": name, "r": v(r, "Position Description") or "", "c": v(r, "Category Description") or "",
        "s": int(sal) if isinstance(sal, (int, float)) else None, "d": v(r, "LEAName") or "",
        "t": (v(r, "LEAType Description") or "").strip(), "sc": v(r, "School") or "",
        "y": v(r, "Years In ED"), "g": v(r, "Degree Description") or "", "ft": v(r, "FT/PT") == "Full Time",
    })

def stats(ps):
    ft = [p for p in ps if p["ft"] and p["s"]]
    t = [p["s"] for p in ft if p["c"] == "Classroom Teachers"]
    a = [p["s"] for p in ft if p["c"] != "Classroom Teachers"]
    return {"staff": len(ps), "teachers": sum(p["c"] == "Classroom Teachers" for p in ps),
            "teacher_avg": round(statistics.mean(t)) if t else None,
            "teacher_median": round(statistics.median(t)) if t else None,
            "other_avg": round(statistics.mean(a)) if a else None}

summary = {"year": year, "snapshot": snap, "source": "Pennsylvania Department of Education, Professional Personnel Individual Staff Report",
           "state": stats([p for ps in people.values() for p in ps]), "counties": {}}
search = []
for county, ps in sorted(people.items()):
    ps.sort(key=lambda p: (p["d"], p["n"]))
    byd = defaultdict(list)
    for p in ps:
        byd[p["d"]].append(p)
    summary["counties"][county] = {**stats(ps), "districts": {d: {**stats(x), "type": x[0]["t"]} for d, x in sorted(byd.items())}}
    for p in ps:
        del p["t"]
    (out / "county" / f"{county.replace(' ', '_')}.json").write_text(json.dumps(ps, separators=(",", ":")))
    search += [[p["n"], county, p["d"]] for p in ps]
(out / "summary.json").write_text(json.dumps(summary, separators=(",", ":")))
(out / "search.json").write_text(json.dumps(search, separators=(",", ":")))
print(year, snap, len(people), "counties,", len(search), "people; state", summary["state"])
