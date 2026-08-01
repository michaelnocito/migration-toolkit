"""
sheets2.py — the remaining artefact tabs, and the build entry point.

    python sheets2.py

Every tab here is flat and formula-free except Reconciliation and Linkage
Check, which are calculations by nature and are flagged as Excel-only.
"""

import os

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation

from build_toolkit import (
    OUT, ROLES, schedule, business_days,
    H2, BODY, BODY_B, SMALL, FILLIN, HEAD, HEAD_FILL, BORDER,
    style_header, write_row,
)
from sheets import sheet_readme, sheet_plan, sheet_overview, note, STATUSES

from datetime import date


def _tab(wb, name, headers, widths, example, real, worked, validate=None):
    """One flat artefact tab. Example row in blue on the template, real rows on the example."""
    ws = wb.create_sheet(name)
    style_header(ws, headers, widths)
    r = 2
    if worked:
        for row in real:
            write_row(ws, r, row)
            r += 1
    else:
        write_row(ws, r, example, font=FILLIN)
        r += 1
        note(ws, r + 1, 'The blue row is an example of the format. Delete it and use your own.')
    if validate:
        col, formula = validate
        dv = DataValidation(type='list', formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f'{col}2:{col}200')
    return ws


def task_window(tid):
    """The start and finish of one task in the plan."""
    r = next(r for r in schedule() if r['id'] == tid)
    return r['start'], r['finish']


def raised(tid):
    """An action is raised when its task starts."""
    return task_window(tid)[0]


def due(tid, plus=0):
    """An action is due when its task finishes, or a few days after."""
    d = task_window(tid)[1]
    return business_days(d, plus) if plus else d


def sheet_action_log(wb, worked):
    return _tab(
        wb, 'Action Log',
        ['Action ID', 'Date raised', 'Source', 'Related Task ID', 'Action or decision needed',
         'Owner', 'Status', 'Due', 'Resolution / notes'],
        [10, 12, 20, 14, 52, 22, 13, 12, 46],
        example=['A001', raised('1.6'), 'Kickoff meeting', '1.6',
                 'Client to send the legacy systems list and a sample export',
                 ROLES['cit'], 'Open', due('1.6'), ''],
        real=[
            ['A001', raised('1.1'), 'Internal handoff', '1.1',
             'Sales to share the signed scope and the promises log',
             ROLES['sales'], 'Done', due('1.1'), 'Received. Two promises not in scope, logged as CR-01.'],
            ['A002', raised('1.6'), 'Kickoff meeting', '1.6',
             'Client to send the legacy systems list and a sample export',
             ROLES['cit'], 'Done', due('1.6'), 'Export method proven.'],
            ['A003', raised('1.3'), 'Kickoff meeting', '1.3',
             'Name the one person who decides on data questions',
             ROLES['cpm'], 'Done', due('1.3'), 'Client Data Owner named. Saved a fortnight later.'],
            ['A004', raised('2.3'), 'Profiling', '2.3',
             'Decide what happens to the 1,204 records with no date of birth',
             ROLES['cdo'], 'Done', due('2.3'), 'Move with the field blank. Flagged for post go-live cleanup.'],
            ['A005', raised('2.3'), 'Profiling', '2.3',
             'Confirm records before 2019 are archive only and not migrating',
             ROLES['cpm'], 'Done', due('2.3'), 'Confirmed. Cut the volume by about a third.'],
            ['A006', raised('3.3'), 'Email', '3.3',
             'Decide the unique ID format: client number or record number',
             ROLES['cdo'], 'Done', due('3.3'), 'Client number. It is on the paper files too.'],
            ['A007', raised('DD.2'), 'Call', 'DD.2',
             'Approve the scanning vendor and the chain of custody document',
             ROLES['cpm'], 'Done', due('DD.2'), 'Approved. Custody log signed at each handover.'],
            ['A008', raised('5.3'), 'Dry run', '5.3',
             'Loader silently truncates notes over 4,000 characters',
             ROLES['lead'], 'Done', due('5.3'), 'Split into a linked note record. Logged in the loader notes.'],
            ['A009', raised('6.4'), 'UAT', '6.4',
             'Two testers report service type showing as blank on older records',
             ROLES['lead'], 'Done', due('6.4'), 'Free-text variant missed by the picklist map. Rule added, reloaded.'],
            ['A010', raised('8.2'), 'Hypercare', '8.2',
             'Client asks for a count of documents loaded per year for their auditor',
             ROLES['lead'], 'Open', due('8.2'), ''],
        ],
        worked=worked, validate=('G', '"Open,Done,Blocked,Cancelled"'))


def sheet_change_requests(wb, worked):
    return _tab(
        wb, 'Change Requests',
        ['CR ID', 'Date raised', 'Raised by', 'What is being asked for', 'In signed scope?',
         'Impact on timeline', 'Impact on cost', 'Decision', 'Decided by', 'Date decided'],
        [8, 12, 20, 50, 15, 20, 16, 34, 20, 13],
        example=['CR-01', raised('1.2'), ROLES['cpm'],
                 'Add a second legacy system that was not in the export',
                 'No', 'Plus 2 weeks', 'Plus 1 week effort',
                 'Routed to the account owner, not absorbed', ROLES['sales'], due('1.3')],
        real=[
            ['CR-01', raised('1.2'), ROLES['sales'],
             'Sales promised a custom field for referral source that is not in the target',
             'No', 'None if done now', 'Half a day',
             'Accepted. Small, and it was promised in the sale.', ROLES['cpm'], due('1.3')],
            ['CR-02', raised('3.1'), ROLES['cdo'],
             'Migrate the scheduling history as well as the client and visit records',
             'No', 'Plus 3 weeks', 'Plus 2 weeks effort',
             'Two doors offered: move go-live, or defer to phase two. Client chose phase two.',
             ROLES['cpm'], due('3.1')],
            ['CR-03', raised('3.4'), ROLES['sme'],
             'Keep the legacy note formatting exactly as it appears today',
             'No', 'Plus 1 week', 'Plus 3 days',
             'Declined. Explained what the target can and cannot hold, agreed plain text.',
             ROLES['cpm'], due('3.4')],
            ['CR-04', raised('4.4'), ROLES['cpm'],
             'Bring the go-live forward by one week to suit a board meeting',
             'No', 'Minus 1 week', 'None',
             'Declined. UAT sign-off would have been skipped. Reason put in writing.',
             ROLES['lead'], due('4.4')],
        ],
        worked=worked, validate=('E', '"Yes,No,Partly"'))


def sheet_field_mapping(wb, worked):
    return _tab(
        wb, 'Field Mapping',
        ['Source field', 'Source example', 'Target field', 'Transformation rule',
         'Required?', 'Status', 'Signed off by', 'Date signed'],
        [26, 26, 28, 50, 11, 13, 20, 13],
        example=['client_name', 'Smith, John', 'First Name / Last Name',
                 'Split on the comma into two fields', 'Yes', 'Mapped', ROLES['cdo'], gate_dates()['3']],
        real=[
            ['client_name', 'Smith, John', 'First Name / Last Name',
             'Split on the comma into two fields. Trim spaces.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['client_no', 'NW-4471', 'Client ID (unique key)',
             'Use as the unique ID. Ties records and documents together.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['dob', '01/02/1950 (text)', 'Date of Birth',
             'Parse text to date as MM/DD/YYYY. Ambiguous values go to the exception list.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['status_cd', 'A', 'Client Status',
             'A to Active, I to Inactive, D to Discharged. Anything else to the exception list.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['phone', '(856) 555-1212', 'Primary Phone',
             'Strip formatting to digits only. Fewer than 10 digits to the exception list.', 'No', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['svc_type', 'home aide / HHA / H.H.A.', 'Service Type (picklist)',
             'Map every free-text variant to one picklist value. Variant list held separately.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['notes', 'free text, any length', 'Client Notes',
             'Target truncates over 4,000 characters. Split the overflow into a linked note.', 'No', 'Signed off', ROLES['cdo'], due('5.4')],
            ['referral_src', 'word of mouth', 'Referral Source (custom)',
             'Custom field added under CR-01.', 'No', 'Signed off', ROLES['cpm'], gate_dates()['3']],
            ['(paper file)', 'consent form, scanned', 'Document: type, date, author, client link',
             'Indexed by the scanning vendor to the four target metadata fields.', 'Yes', 'Signed off', ROLES['cdo'], gate_dates()['3']],
            ['legacy_sched', 'visit schedule history', '(not migrating)',
             'Out of scope. Deferred to phase two under CR-02.', 'No', 'Excluded', ROLES['cpm'], due('3.1')],
        ],
        worked=worked, validate=('F', '"Not started,In review,Mapped,Signed off,Excluded"'))


def exc(n):
    """Exceptions are resolved while the client works the list in task 4.5."""
    return business_days(task_window('4.5')[0], n)


def sheet_exceptions(wb, worked):
    return _tab(
        wb, 'Exception Sheet',
        ['Exception ID', 'Record ID', 'Field', 'Issue', 'Severity', 'Client decision',
         'Status', 'Date resolved'],
        [12, 16, 20, 42, 11, 44, 13, 13],
        example=['E001', 'NW-4471', 'Date of Birth', 'Missing a required value', 'High',
                 'Client to supply from the paper chart', 'Open', None],
        real=[
            ['E001', 'NW-4471', 'Date of Birth', 'Missing a required value', 'High',
             'Supplied from the paper chart', 'Resolved', exc(0)],
            ['E002', 'NW-4471 / NW-8123', 'Client record', 'Possible duplicate: same name and date of birth',
             'High', 'Confirmed a duplicate. Keep NW-4471, merge the visit history.', 'Resolved', exc(1)],
            ['E003', 'NW-3290', 'Primary Phone', 'Three digits, not a valid number', 'Low',
             'Leave blank and correct after go-live', 'Resolved', exc(1)],
            ['E004', 'NW-5567', 'Service Type', 'Free-text value not in the picklist', 'Medium',
             'Map to Home Health Aide', 'Resolved', exc(3)],
            ['E005', 'D-2204', 'Client link', 'Document has no matching client record', 'High',
             'Re-indexed to NW-4471 by the vendor', 'Resolved', exc(4)],
            ['E006', 'D-2210', 'Scan quality', 'Paper scan is unreadable', 'Medium',
             'Vendor to re-scan at a higher resolution', 'Resolved', exc(5)],
            ['E007', 'NW-0099', 'Date of Birth', 'Date is 02/03/1948, format ambiguous', 'Medium',
             'Confirmed as 3 February from the paper chart', 'Resolved', exc(2)],
            ['E008', '1,204 records', 'Date of Birth', 'Missing across a large batch', 'Medium',
             'Accepted. Move blank, clean up after go-live. Logged as A004.', 'Accepted', due('2.3')],
        ],
        worked=worked, validate=('G', '"Open,Resolved,Accepted,Excluded"'))


def gate_dates():
    """Gate dates come from the plan, so the two tabs cannot drift apart."""
    return {r['id'].split('.')[0]: r['finish'] for r in schedule() if r['gate']}


def sheet_gates(wb, worked):
    g = gate_dates()
    return _tab(
        wb, 'Gate Sign-off',
        ['Gate', 'Stage', 'What is being signed', 'Signed by', 'Role', 'Date', 'Evidence held'],
        [10, 34, 46, 22, 20, 13, 34],
        example=['G1', 'Stage 1 — Kickoff and Scope', 'The signed scope, including the exclusion list',
                 'Name', ROLES['cpm'], g['1'], 'Email, saved to 01-scope'],
        real=[
            ['G1', 'Stage 1 — Kickoff and Scope', 'Scope, including the exclusion list',
             'A. Reyes', ROLES['cpm'], g['1'], 'Email, saved to 01-scope'],
            ['G2', 'Stage 2 — Profile the Source', 'Profiling report and the decisions taken from it',
             'A. Reyes', ROLES['cpm'], g['2'], 'Report v1.2, countersigned'],
            ['G3', 'Stage 3 — Map the Fields', 'The field map, version frozen',
             'J. Okafor', ROLES['cdo'], g['3'], 'Map v3.0 signed. Working copy kept separate.'],
            ['G4', 'Stage 4 — Clean and De-dupe', 'Exception list closed or formally accepted',
             'J. Okafor', ROLES['cdo'], g['4'], 'Exception sheet, 8 items, all answered'],
            ['G5', 'Stage 5 — The Dry Run', 'Clean reconciliation in the sandbox',
             'Migration Lead', ROLES['lead'], g['5'], 'Reconciliation tab, all Pass'],
            ['G6', 'Stage 6 — User Acceptance Testing', 'UAT passed by the people who tested',
             'A. Reyes', ROLES['cpm'], g['6'], 'Sign-off sheet, 6 testers'],
            # Stage 7 is still In Progress in the plan, so this gate is not signed yet.
            ['G7', 'Stage 7 — Freeze, Cutover, Bridge', 'Go-live accepted',
             '', ROLES['cpm'], None,
             f'Pending. Post-load reconciliation runs to {g["7"]:%d %B}.'],
            ['G8', 'Stage 8 — Hypercare and Close', 'Project closed and handed to Support',
             '', ROLES['cs'], None, f'Pending. Hypercare closes {g["8"]:%d %B}.'],
        ],
        worked=worked)


def sheet_reconciliation(wb, worked):
    ws = wb.create_sheet('Reconciliation')
    style_header(ws, ['Check', 'Source count', 'Target count', 'Difference', 'Result', 'When run', 'Notes'],
                 [34, 15, 15, 13, 12, 16, 40])
    rows = ([['Client records', 1482, 1482, None, None, 'After cutover', ''],
             ['Visit records', 58740, 58740, None, None, 'After cutover', ''],
             ['Documents (scanned and native)', 6310, 6310, None, None, 'After cutover', ''],
             ['Active clients', 913, 913, None, None, 'After cutover', ''],
             ['Control total — balances', 284655, 284655, None, None, 'After cutover', 'Sum, not a count'],
             ['Documents with a client link', 6310, 6310, None, None, 'After cutover', 'See Linkage Check']]
            if worked else
            [['Client records', 0, 0, None, None, 'Dry run', 'Replace with your own checks']])
    r = 2
    for row in rows:
        write_row(ws, r, row, font=BODY if worked else FILLIN)
        ws.cell(row=r, column=4, value=f'=C{r}-B{r}').font = BODY
        ws.cell(row=r, column=4).border = BORDER
        ws.cell(row=r, column=5, value=f'=IF(D{r}=0,"Pass","FAIL")').font = BODY_B
        ws.cell(row=r, column=5).border = BORDER
        r += 1
    note(ws, r + 1,
         'Run the same checks before the load and after it. A difference of zero on every row is '
         'the only pass. This tab uses formulas, so it will not import to Smartsheet.')


def sheet_linkage(wb, worked):
    ws = wb.create_sheet('Linkage Check')
    style_header(ws, ['Document ID', 'Document type', 'Client ID on the document',
                      'Found in records?', 'Result', '', 'Client IDs in the target'],
                 [14, 22, 22, 16, 30, 4, 22])
    docs = ([['D-2201', 'Consent form', 'NW-4471'], ['D-2202', 'Care plan', 'NW-3290'],
             ['D-2203', 'Referral', 'NW-5567'], ['D-2204', 'Assessment', 'NW-4471'],
             ['D-2205', 'Consent form', 'NW-8123'], ['D-2206', 'Care plan', 'NW-0099']]
            if worked else [['D-0001', 'Consent form', 'NW-0001']])
    ids = ['NW-4471', 'NW-3290', 'NW-5567', 'NW-8123', 'NW-0099'] if worked else ['NW-0001']
    r = 2
    for d in docs:
        write_row(ws, r, d + [None, None], font=BODY if worked else FILLIN)
        last = 1 + len(ids)
        ws.cell(row=r, column=4, value=f'=IF(COUNTIF($G$2:$G${last},C{r})>0,"Yes","NO")').font = BODY
        ws.cell(row=r, column=4).border = BORDER
        ws.cell(row=r, column=5,
                value=f'=IF(D{r}="Yes","Tied to a record","ORPHAN — fix before sign-off")').font = BODY_B
        ws.cell(row=r, column=5).border = BORDER
        r += 1
    for i, cid in enumerate(ids, start=2):
        c = ws.cell(row=i, column=7, value=cid)
        c.font, c.border = BODY, BORDER
    note(ws, r + 1,
         'Column G is the list of client IDs that exist in the target. An orphaned document is a '
         'compliance problem, not a tidy-up job. This tab uses formulas, so it will not import to '
         'Smartsheet.')


def build(worked):
    wb = Workbook()
    wb.remove(wb.active)
    rows = schedule()
    sheet_readme(wb, worked)
    last = sheet_plan(wb, rows, worked)
    sheet_overview(wb, worked, last)
    sheet_action_log(wb, worked)
    sheet_change_requests(wb, worked)
    sheet_field_mapping(wb, worked)
    sheet_exceptions(wb, worked)
    sheet_reconciliation(wb, worked)
    sheet_linkage(wb, worked)
    sheet_gates(wb, worked)
    wb.move_sheet('Read Me', offset=-len(wb.sheetnames))
    os.makedirs(OUT, exist_ok=True)
    name = ('Data-Migration-Toolkit-WORKED-EXAMPLE.xlsx' if worked
            else 'Data-Migration-Toolkit-TEMPLATE.xlsx')
    path = os.path.join(OUT, name)
    wb.save(path)
    return path


if __name__ == '__main__':
    for w in (False, True):
        p = build(w)
        print(('worked example' if w else 'template').ljust(16), '->', p)
