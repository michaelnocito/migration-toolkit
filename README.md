# The Data Migration Toolkit

The working sheets for running a data migration end to end. Sold alongside
**The Data Migration Playbook**, which is the method; this is the doing.

```
python sheets2.py
```

Writes both workbooks into `dist/`:

| File | What it is |
|---|---|
| `Data-Migration-Toolkit-TEMPLATE.xlsx` | Blank, with one blue example row per tab |
| `Data-Migration-Toolkit-WORKED-EXAMPLE.xlsx` | A full engagement, mid-cutover |

## The shareable PDF

```
python build_pdf.py
```

Writes `dist/Data-Migration-Toolkit.pdf`, nine landscape pages built from the
worked example. Page 1 stands alone as a one-page summary, the rest shows every
tab. This is for application forms and email threads that will only take one
attachment; the workbook is still the tool.

## The two rules the build follows

**1. The plan follows the articles.** The task list is the eight stages from
`analyst-prep-kit/guides/data-migration-stages`, not the five-step version in
the original demo file. Profiling, the dry run and UAT were missing there and
each is a stage with its own gate. 56 tasks, 8 gates, plus the digitization and
backfile workstreams.

**2. The plan tab imports into Smartsheet.** Header on row 1, no merged cells,
no title rows, real dates, no formulas, and a Predecessors column holding row
numbers. Smartsheet cannot import a cross-sheet formula, so the three tabs that
carry formulas are flagged Excel-only in the Read Me.

| Tab | Smartsheet |
|---|---|
| Migration Plan, Action Log, Change Requests, Field Mapping, Exception Sheet, Gate Sign-off | imports clean |
| Overview, Reconciliation, Linkage Check | Excel only, formulas |

## Everything in it is fictional

`Northwind Care Services` moving from `CareTrack 4.2` to the `Meridian Care
Platform`. Every client, system, identifier and number is invented. Owners are
**roles**, not people, so a buyer swaps in their own team and so no real
engagement is described.

The original file this grew from was interview preparation and named a real
company. None of that survives here, and it must not come back.

## Verifying a build

`scripts/recalc.py` from the xlsx skill needs LibreOffice and does not run on
Windows. Verify through Excel instead:

- open both workbooks, force a full rebuild, and scan for `#` errors
- check Overview computes: the worked example should read 79% overall
- the literal `#` in `Migration Plan!A1` is the row-number column header, not an
  error

## Files

- `build_toolkit.py` — the task model, the schedule, the house style
- `sheets.py` — Read Me, Migration Plan, Overview
- `sheets2.py` — the artefact tabs, and the entry point
