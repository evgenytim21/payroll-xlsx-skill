"""
Applies the composite-key matching logic described in SKILL.md to the demo
workbook produced by generate_demo_workbook.py, and prints a per-person
status: Active / Transferred / Terminated / New hire, plus total rate
across all rows for people with multiple concurrent positions.

Run generate_demo_workbook.py first.
"""
import openpyxl
from collections import defaultdict

wb = openpyxl.load_workbook("demo_payroll.xlsx", data_only=True)


def read_sheet(ws):
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        key, dept, sub, name, pos, rate = row
        rows.append({
            "key": key, "dept": dept, "sub": sub,
            "name": name, "pos": pos, "rate": rate,
        })
    return rows


prev_rows = read_sheet(wb["Previous"])
cur_rows = read_sheet(wb["Current"])

cur_by_key = {r["key"]: r for r in cur_rows}
cur_names = {r["name"] for r in cur_rows}

# total current rate per person, across all positions (handles multi-position)
cur_total_by_name = defaultdict(float)
for r in cur_rows:
    cur_total_by_name[r["name"]] += r["rate"]

prev_names = {r["name"] for r in prev_rows}

print(f"{'Name':<14}{'Prev key':<14}{'Status':<24}{'Cur total rate'}")
seen = set()
for r in prev_rows:
    if r["name"] in seen:
        continue
    seen.add(r["name"])

    direct_hit = cur_by_key.get(r["key"])
    if direct_hit:
        status = "Active"
    elif r["name"] in cur_names:
        status = "Transferred department/role"
    else:
        status = "Terminated"

    total = cur_total_by_name.get(r["name"], 0)
    print(f"{r['name']:<14}{r['key']:<14}{status:<24}{total}")

# anyone in Current but not in Previous at all -> new hire
for r in cur_rows:
    if r["name"] not in prev_names and r["name"] not in seen:
        seen.add(r["name"])
        print(f"{r['name']:<14}{'-':<14}{'New hire':<24}{cur_total_by_name[r['name']]}")
