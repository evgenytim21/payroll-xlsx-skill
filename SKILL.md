---
name: payroll-xlsx-skill
description: |
  A Claude Skill for safely automating payroll/compensation calculations in large
  Excel workbooks (hundreds to thousands of rows) using openpyxl, without corrupting
  pivot tables, formulas, or the file itself. Covers composite-key VLOOKUP matching
  between period snapshots, detecting employee status changes (active / transferred /
  terminated) when a lookup key breaks, and handling employees with multiple
  concurrent positions. Use this skill whenever a task involves editing a payroll,
  compensation, or grade/rate Excel file with openpyxl and needs to preserve formulas,
  pivot tables, and file integrity across repeated edits.
---

# Payroll XLSX Skill

Extracted and generalized from a production skill used to run monthly payroll
reconciliation for an organization with several hundred employees across multiple
departments. The underlying technique is domain-agnostic: any workbook that tracks
people/entities across two time snapshots and needs a resilient key-matching and
status-detection logic can reuse it.

## Problem this solves

Payroll and compensation workbooks are usually one wide sheet (500-5000+ rows) with
formulas, pivot tables, and cross-sheet lookups built up over years. An AI agent (or
any script) editing such a file with `openpyxl` will silently corrupt it in a handful
of predictable ways: pivot table relationships break, the ZIP container gets
truncated on network/mounted drives, formulas get replaced by stale cached values, or
a second `save()` call overwrites the first one's changes. This skill is a checklist
and code template to avoid all of that, plus the actual matching logic used to
reconcile "who is still employed, who moved department, who left" between two
snapshots of the same roster.

---

## Excel version constraints

Assume the target file was built in Excel 2021/2019 (not necessarily Microsoft 365).

**Safe to use:** `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `IFERROR`,
`VLOOKUP`, `MATCH`, `COUNTIF`, `SUMIF`, `CHOOSE`, dynamic arrays.

**Avoid unless you have confirmed Microsoft 365:** `LAMBDA`, `LET`, `BYROW`, `BYCOL`,
`MAKEARRAY`, `SCAN`, `REDUCE`, `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`.

---

## Critical rules when editing the file

1. **Version-stamped backup before every operation.**
   ```python
   from datetime import datetime
   import shutil

   ts = datetime.now().strftime('%Y%m%d_%H%M')
   shutil.copy2(SRC, f'{WORK_DIR}/backup_{ts}.xlsx')
   ```

2. **Never call `openpyxl`'s `wb.save()` on a file that contains pivot tables.**
   `openpyxl` rewrites every sheet's XML on save, which breaks pivot table
   relationships (`xl/worksheets/_rels/sheetN.xml.rels`). If a sheet is a pivot
   table, edit the underlying XML directly with `zipfile` instead of loading the
   whole workbook through `openpyxl`.

3. **Write through a local temp path, then copy to the destination.** Writing
   directly to a network share or a synced/mounted folder can truncate the ZIP's
   End Of Central Directory record, producing a file Excel refuses to open.
   ```python
   import zipfile, shutil

   TEMP = '/tmp/result.xlsx'
   with zipfile.ZipFile(SRC, 'r') as z_in:
       with zipfile.ZipFile(TEMP, 'w', zipfile.ZIP_DEFLATED) as z_out:
           for name in z_in.namelist():
               data = new_xml if name == target_sheet else z_in.read(name)
               z_out.writestr(name, data)

   assert open(TEMP, 'rb').read().rfind(b'PK\x05\x06') > 0, "corrupted: EOCD not found"
   shutil.copy2(TEMP, DEST)
   ```

4. **Exactly one `wb.save()` per script run.** Calling it twice against the same
   workbook silently corrupts the file (the second call can write over an
   inconsistent in-memory state).

5. **Always use absolute paths.**

6. **Load with `openpyxl.load_workbook(path)` — never `data_only=True`** when you
   need formulas to remain formulas rather than being replaced by their last
   cached value.

7. **Verify ZIP integrity before touching the file:**
   ```python
   with zipfile.ZipFile(INPUT) as z:
       bad = z.testzip()
   if bad:
       raise RuntimeError(f"corrupted member: {bad} — restore from backup")
   ```

8. **`IFERROR(..., 0)`, never `IFERROR(..., "")`**, on any formula that feeds a
   pivot table. An empty string in a numeric pivot source produces `#N/A` in the
   pivot, `0` does not.

---

## Composite-key matching between two roster snapshots

The core recurring problem: you have a "previous period" sheet and a "current
period" sheet, both listing people with a department/subdivision and a rate. You
need to compute, per person, whether they are still active, changed department, or
left — and carry their new rate into a working sheet.

**Composite key** = `Subdivision + Employee name` (concatenated with no separator),
built with a helper column in both sheets:
```
=CONCATENATE(SubdivisionCell, EmployeeNameCell)
```

Use this key as the `VLOOKUP`/lookup column between snapshots. It disambiguates
employees who share a name across different subdivisions.

**The key breaks when someone changes department.** A straight `VLOOKUP` on the
composite key returns nothing for anyone whose subdivision changed between
snapshots — that lookup failure alone doesn't tell you if they left or just moved.
Resolve it with a secondary `MATCH` on the name column alone against the current
snapshot:

```
=IF(AND(ISNUMBER(CurrentRateLookup), CurrentRateLookup > 0),
  "Active",
  IF(ISNUMBER(MATCH(EmployeeName, CurrentSheet!$NameColumn:$NameColumn, 0)),
    "Transferred department/role",
    "Terminated"
  )
)
```

**Employees with multiple concurrent positions** (e.g. someone holding a partial
role in two subdivisions) will have more than one row and more than one composite
key. To total their compensation across all rows, aggregate by **name alone**, not
by the composite key:

```
=SUMIF(CurrentSheet!$NameColumn:$NameColumn, PersonName, CurrentSheet!$RateColumn:$RateColumn)
```

---

## Reconciling against an external "actuals" file (e.g. from accounting)

External actuals files are often hierarchically structured (a department header row
followed by employee rows, rather than one flat table). Detect employee rows by a
non-empty "position" column, then pull department/subdivision back from your own
roster by matching on name:

```
=IF(PositionCell <> "",
  IFERROR(
    XLOOKUP(NameCell, '[roster.xlsx]Current'!$NameColumn, '[roster.xlsx]Current'!$DeptColumn, "New hire"),
  "New hire"), "")
```

Prefer `INDEX/MATCH` over `XLOOKUP` when duplicate names (multi-position employees)
are common — `XLOOKUP` only returns the first match, which silently drops the
others.

---

## Reference script template

```python
import openpyxl
import shutil
import zipfile
from datetime import datetime

# === paths — replace before running ===
SRC = '/absolute/path/to/roster.xlsx'
DEST = '/absolute/path/to/output/roster_updated.xlsx'
WORK_DIR = '/absolute/path/to/backup_folder'

# 1. Integrity check
with zipfile.ZipFile(SRC) as z:
    bad = z.testzip()
    if bad:
        raise RuntimeError(f"corrupted: {bad}")

# 2. Backup
ts = datetime.now().strftime('%Y%m%d_%H%M')
shutil.copy2(SRC, f'{WORK_DIR}/backup_{ts}.xlsx')

# 3. Load without data_only — keep formulas as formulas
wb = openpyxl.load_workbook(SRC)

# === edits go here ===
ws = wb['Current']
for row in range(2, ws.max_row + 1):
    ws.cell(row, 12).value = (
        f"=IFERROR(VLOOKUP(A{row}, 'Rates'!A:DI, 113, 0), 0)"
    )
    ws.cell(row, 15).value = (
        f'=IF(AND(ISNUMBER(L{row}), L{row}>0), "Active",'
        f'IF(ISNUMBER(MATCH(D{row}, \'Rates\'!$D:$D, 0)),'
        f'"Transferred", "Terminated"))'
    )

# 4. One save(), to a temp path, then copy over
TEMP = '/tmp/result.xlsx'
wb.save(TEMP)

with open(TEMP, 'rb') as f:
    assert f.read().rfind(b'PK\x05\x06') > 0, "EOCD not found — file corrupted"

shutil.copy2(TEMP, DEST)
print(f"done -> {DEST}")
```

---

## Common failures and fixes

| Symptom | Cause | Fix |
|---|---|---|
| `BadZipFile` on open | Two `wb.save()` calls, or writing directly to a mounted/network path | One `save()` -> local temp -> `shutil.copy2` |
| `#N/A` inside a pivot table | An error value reached a pivot source cell | `IFERROR(..., 0)`, never `""` |
| Terminated people show as "Active" | `IFERROR` returned `0`, and `ISNUMBER(0)` is `TRUE` | Guard with `AND(ISNUMBER(x), x>0)`, not `ISNUMBER(x)` alone |
| Negative adjustment values | Subtraction formula without a direction check | `IF(new>old, new-old, 0)` |
| Multi-position employee not found by lookup | Composite key changed because one of their rows changed subdivision | Aggregate with `SUMIF` on name alone |
| Person shows "Terminated" while still on the current roster | Composite key mismatch after a department change | Add a secondary `MATCH` on the name column |
| Pivot table breaks after script run | `openpyxl.save()` rewrote `_rels` for a pivot sheet | Edit that sheet's XML via `zipfile`, don't load it through `openpyxl` |

---

## License

MIT — see `LICENSE`.
