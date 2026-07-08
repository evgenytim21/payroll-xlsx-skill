# payroll-xlsx-skill

A [Claude Skill](https://docs.claude.com/en/docs/agents-and-tools/agent-skills) for
safely editing large payroll/compensation Excel workbooks with `openpyxl`, without
corrupting pivot tables, formulas, or the file container.

It packages two things that are hard to get right ad hoc, every time an AI agent (or
a script) touches a multi-thousand-row payroll file:

1. **File-safety rules** for `openpyxl` on real-world `.xlsx` files: backups, single
   `save()` calls, ZIP integrity checks, pivot-table-safe editing, and the specific
   truncation bug that shows up when writing directly to a network/mounted drive.
2. **Composite-key matching logic** to reconcile two snapshots of the same roster
   (e.g. "March rates" vs "December rates") and classify every person as active,
   transferred, or terminated — including the edge cases of people who changed
   department (breaking the naive lookup key) and people holding multiple concurrent
   positions.

## Origin

This is a generalized extraction of a skill originally built for monthly payroll
reconciliation at a research organization with several hundred employees across
multiple departments and funding sources. All organization-specific data,
department names, and formulas tied to that workbook's exact layout have been
removed; what's left is the reusable technique.

## Usage

Drop `SKILL.md` into your Claude Skills directory (or point Claude at this repo) so
it triggers automatically whenever a task involves editing a payroll/compensation
`.xlsx` file with `openpyxl`. See `examples/` for a runnable demonstration against
synthetic data.

## Examples

- `examples/generate_demo_workbook.py` — builds a small synthetic two-snapshot
  roster workbook (fake names, fake numbers) to test the technique against.
- `examples/reconcile_snapshots.py` — applies the composite-key matching logic from
  `SKILL.md` to that demo workbook and prints the resulting status per person.

```bash
pip install openpyxl
python examples/generate_demo_workbook.py
python examples/reconcile_snapshots.py
```

## License

MIT — see `LICENSE`.
