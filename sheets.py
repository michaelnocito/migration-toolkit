"""
sheets.py — the sheet builders and the entry point.

    python sheets.py

The task model, styling and schedule live in build_toolkit.py. This file turns
them into the two workbooks. Split in two so the plan can be edited without
scrolling past a thousand lines of formatting.
"""

import os
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from build_toolkit import (
    OUT, CLIENT, LEGACY, TARGET, KICKOFF, ROLES, schedule,
    H1, H2, HEAD, HEAD_FILL, BODY, BODY_B, SMALL, FILLIN,
    PHASE_FILL, GATE_FILL, BORDER, WRAP, style_header, write_row,
)

STATUSES = '"Not Started,In Progress,Done,Blocked,N/A"'


def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = SMALL
    c.alignment = Alignment(vertical='top', wrap_text=True)


def sheet_readme(wb, worked):
    ws = wb.create_sheet('Read Me')
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 92
    ws['A1'] = 'The Data Migration Toolkit'
    ws['A1'].font = H1
    ws['A2'] = 'WORKED EXAMPLE' if worked else 'TEMPLATE'
    ws['A2'].font = H2

    lines = [
        ('What this is',
         'The working sheets for running a data migration end to end, one tab per artefact, '
         'in the order you need them.'),
        ('The eight stages',
         'Kickoff and scope. Profile the source. Map the fields. Clean and de-dupe. The dry run. '
         'User acceptance testing. Freeze, cutover and bridge. Hypercare and close. Every stage '
         'ends at a gate, and a gate is a stage you do not leave until somebody signs.'),
        ('', ''),
        ('THE TABS', ''),
        ('Overview', 'Progress by stage, calculated from the plan.'),
        ('Migration Plan', 'The task list. Set Status and % Complete as you go.'),
        ('Action Log', 'Every action and decision, with an owner and a date. Your chase list.'),
        ('Change Requests', 'Anything asked for that was not in the signed scope. Log it the same day.'),
        ('Field Mapping', 'Source field, target field, the rule, and who signed it off.'),
        ('Exception Sheet', 'What the cleaning rules could not fix. The client decides each one.'),
        ('Reconciliation', 'Counts and control totals, source against target. Run before and after.'),
        ('Linkage Check', 'Every document ties to a record. Anything that does not is an orphan.'),
        ('Gate Sign-off', 'One row per gate, who signed and when. This is your evidence.'),
        ('', ''),
        ('IMPORTING TO SMARTSHEET', ''),
        ('What imports cleanly',
         'Migration Plan, Action Log, Change Requests, Field Mapping, Exception Sheet and Gate '
         'Sign-off are built for it: header on row 1, no merged cells, no formulas, real dates.'),
        ('What does not',
         'Overview, Reconciliation and Linkage Check use formulas. Smartsheet cannot import a '
         'cross-sheet formula. Import those only if you intend to rebuild the formulas as '
         'Smartsheet column formulas. They work as they are in Excel.'),
        ('How to import',
         'File, then Import, then Microsoft Excel. Tick "first row is a header". Smartsheet takes '
         'one sheet per file, so save the tab you want as its own workbook first.'),
        ('Predecessors',
         'The Predecessors column holds row numbers, which is what Smartsheet expects. Switch on '
         'Dependencies in Project Settings after import and it wires the chain up for you.'),
        ('Hierarchy',
         'Excel cannot carry indentation across. After import, select the tasks under each stage '
         'row and indent them once to rebuild the parent and child structure.'),
        ('Column types',
         'After import: Status to a dropdown (Not Started, In Progress, Done, Blocked, N/A), '
         '% Complete to a percentage, Owner to a contact column, Start and Finish to dates.'),
    ]
    if worked:
        lines += [
            ('', ''),
            ('ABOUT THIS EXAMPLE', ''),
            ('The engagement',
             f'{CLIENT} moving from {LEGACY} to {TARGET}. Seven years of records plus paper '
             f'files. Kickoff {KICKOFF:%d %B %Y}, currently mid cutover.'),
            ('It is fictional',
             'The client, both systems, every identifier and every number in here are invented '
             'to show the sheets working. No real engagement or client is described.'),
        ]
    else:
        lines += [
            ('', ''),
            ('FILLING IT IN', ''),
            ('Blue text',
             'Every cell in blue is an example showing the format expected. Delete the example '
             'row once you have your own data.'),
            ('Owners are roles',
             'Owners are roles rather than names on purpose. Replace them with your own people.'),
            ('Dates are blank',
             'Set your own kickoff on the Overview tab, then work the durations out from there. '
             'Durations in the plan are a starting point, not a promise.'),
        ]

    r = 4
    for label, text in lines:
        if label and not text:
            ws.cell(row=r, column=1, value=label).font = H2
        elif label:
            a = ws.cell(row=r, column=1, value=label); a.font = BODY_B; a.alignment = WRAP
            b = ws.cell(row=r, column=2, value=text); b.font = BODY; b.alignment = WRAP
        r += 1
    ws.cell(row=r + 1, column=1, value='The Data Migration Toolkit — Michael Nocito').font = SMALL


def sheet_plan(wb, rows, worked):
    ws = wb.create_sheet('Migration Plan')
    style_header(ws, ['#', 'Task ID', 'Task Name', 'Stage', 'Owner', 'Status', '% Complete',
                      'Start', 'Finish', 'Duration (days)', 'Predecessors',
                      'Deliverable / Gate', 'Guide', 'Notes'],
                 [5, 9, 44, 30, 20, 13, 11, 12, 12, 10, 13, 44, 24, 26])

    def status_for(row):
        """The example is live: everything through cutover done, hypercare running."""
        if not worked:
            return 'Not Started', 0
        stage = row['id'].split('.')[0]
        if stage in ('1', '2', '3', '4', '5', '6', 'DD'):
            return 'Done', 1.0
        if stage == '7':
            # Through the bridge import. Reconciliation and the gate are still open.
            return ('Done', 1.0) if row['id'] in ('7.1', '7.2', '7.3', '7.4', '7.5', '7.6') else ('In Progress', 0.5)
        if stage == '8':
            return ('In Progress', 0.3) if row['id'] in ('8.1', '8.2') else ('Not Started', 0)
        return 'Not Started', 0

    r, n, prev = 2, 0, None
    for row in rows:
        if row['parent']:
            write_row(ws, r, ['', row['id'], row['task'], '', '', '', '', '', '', '', '', '', '', ''],
                      font=BODY_B, fill=PHASE_FILL)
            r += 1
            continue
        n += 1
        status, pct = status_for(row)
        pred = prev if (prev and not row['id'].endswith('.1')) else ''
        write_row(ws, r,
                  [n, row['id'], row['task'], row['phase'], row['owner'], status, pct,
                   row['start'] if worked else None, row['finish'] if worked else None,
                   row['dur'], pred, row['deliv'], row['guide'], ''],
                  fill=GATE_FILL if row['gate'] else None)
        if row['gate']:
            ws.cell(row=r, column=3).font = BODY_B
        ws.cell(row=r, column=7).number_format = '0%'
        prev = n
        r += 1

    dv = DataValidation(type='list', formula1=STATUSES, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f'F2:F{r - 1}')
    return r - 1


def _go_live():
    """Read go-live off the plan rather than restating it, so it cannot drift.

    Found by the gate flag, not by task number, so renumbering a stage cannot
    silently point this at the wrong row.
    """
    return next(r['finish'] for r in schedule()
                if r['gate'] and r['id'].startswith('7.'))


def sheet_overview(wb, worked, last_row):
    ws = wb.create_sheet('Overview', 0)
    ws.column_dimensions['A'].width = 36
    ws.column_dimensions['B'].width = 44
    ws['A1'] = 'Data Migration — Live Tracker'
    ws['A1'].font = H1

    facts = [('Client', CLIENT if worked else 'Your client'),
             ('Moving from', LEGACY if worked else 'Legacy system'),
             ('Moving to', TARGET if worked else 'Target system'),
             ('Scope', 'Seven years of records, plus paper' if worked else 'What is in scope'),
             ('Migration lead', ROLES['lead']),
             ('Kickoff', KICKOFF if worked else None),
             ('Target go-live', _go_live() if worked else None)]
    r = 3
    for k, v in facts:
        ws.cell(row=r, column=1, value=k).font = BODY_B
        b = ws.cell(row=r, column=2, value=v)
        b.font = BODY if worked else FILLIN
        if isinstance(v, date):
            b.number_format = 'yyyy-mm-dd'
        r += 1

    r += 1
    ws.cell(row=r, column=1, value='Progress by stage').font = H2
    r += 1
    for col, label in ((1, 'Stage'), (2, '% Done')):
        c = ws.cell(row=r, column=col, value=label)
        c.font, c.fill, c.border = HEAD, HEAD_FILL, BORDER
    r += 1

    stages = [('Stage 1 — Kickoff and Scope', '1'), ('Stage 2 — Profile the Source', '2'),
              ('Stage 3 — Map the Fields', '3'), ('Stage 4 — Clean and De-dupe', '4'),
              ('Stage 5 — The Dry Run', '5'), ('Stage 6 — User Acceptance Testing', '6'),
              ('Stage 7 — Freeze, Cutover, Bridge', '7'), ('Stage 8 — Hypercare and Close', '8'),
              ('Document Digitization (parallel)', 'DD'), ('Backfile (T plus 6 months)', 'BF')]
    rng = f'$B$2:$B${last_row}'
    stat = f'$F$2:$F${last_row}'
    for label, key in stages:
        a = ws.cell(row=r, column=1, value=label); a.font, a.border = BODY, BORDER
        b = ws.cell(row=r, column=2,
                    value=(f"=IFERROR(COUNTIFS('Migration Plan'!{rng},\"{key}.*\","
                           f"'Migration Plan'!{stat},\"Done\")"
                           f"/COUNTIF('Migration Plan'!{rng},\"{key}.*\"),0)"))
        b.font, b.border, b.number_format = BODY, BORDER, '0%'
        r += 1
    a = ws.cell(row=r, column=1, value='OVERALL'); a.font, a.border = BODY_B, BORDER
    b = ws.cell(row=r, column=2,
                value=f"=IFERROR(COUNTIF('Migration Plan'!{stat},\"Done\")"
                      f"/COUNTA('Migration Plan'!{stat}),0)")
    b.font, b.border, b.number_format = BODY_B, BORDER, '0%'
    note(ws, r + 2,
         'This tab uses cross-sheet formulas, so it will not import to Smartsheet. See the Read Me.')
