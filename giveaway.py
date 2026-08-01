"""
giveaway.py — the standalone Gate Sign-off Sheet.

    python giveaway.py

One artefact, complete and usable on its own: the eight gates of a data
migration, who signed each one, when, and what evidence you are holding.

It is deliberately the sheet that makes somebody want the other nine rather
than the one that replaces them. Reconciliation is the sharper tab and stays
in the paid toolkit.

Three tabs: how to use it, a blank sheet to fill in, and the same sheet filled
in for a fictional engagement so the format is unambiguous.
"""

import os
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from build_toolkit import (
    OUT, CLIENT, LEGACY, TARGET, ROLES,
    H1, H2, BODY, BODY_B, SMALL, FILLIN, BORDER, WRAP,
    style_header, write_row,
)
from sheets2 import gate_dates

GATES = [
    ('G1', 'Stage 1 — Kickoff and Scope', 'Scope, including the exclusion list'),
    ('G2', 'Stage 2 — Profile the Source', 'Profiling report and the decisions taken from it'),
    ('G3', 'Stage 3 — Map the Fields', 'The field map, version frozen'),
    ('G4', 'Stage 4 — Clean and De-dupe', 'Exception list closed or formally accepted'),
    ('G5', 'Stage 5 — The Dry Run', 'Clean reconciliation in the sandbox'),
    ('G6', 'Stage 6 — User Acceptance Testing', 'UAT passed by the people who tested'),
    ('G7', 'Stage 7 — Freeze, Cutover, Bridge', 'Go-live accepted'),
    ('G8', 'Stage 8 — Hypercare and Close', 'Project closed and handed to Support'),
]

# Dates come from the plan in build_toolkit, so this sheet and the toolkit
# always tell the same story.
_G = gate_dates()

FILLED = [
    ('A. Reyes', ROLES['cpm'], _G['1'], 'Email, saved to 01-scope'),
    ('A. Reyes', ROLES['cpm'], _G['2'], 'Report v1.2, countersigned'),
    ('J. Okafor', ROLES['cdo'], _G['3'], 'Map v3.0. Working copy kept separate.'),
    ('J. Okafor', ROLES['cdo'], _G['4'], 'Exception sheet, 8 items, all answered'),
    ('Migration Lead', ROLES['lead'], _G['5'], 'Reconciliation, every row Pass'),
    ('A. Reyes', ROLES['cpm'], _G['6'], 'Sign-off sheet, 6 testers'),
    ('', ROLES['cpm'], None, f'Pending. Post-load reconciliation runs to {_G["7"]:%d %B}.'),
    ('', ROLES['cs'], None, f'Pending. Hypercare closes {_G["8"]:%d %B}.'),
]

HEADERS = ['Gate', 'Stage', 'What is being signed', 'Signed by', 'Role',
           'Date signed', 'Evidence held', 'Status']
WIDTHS = [8, 34, 46, 20, 20, 13, 38, 14]


def gate_tab(wb, name, filled):
    ws = wb.create_sheet(name)
    style_header(ws, HEADERS, WIDTHS)
    for i, (gid, stage, what) in enumerate(GATES):
        row = [gid, stage, what]
        if filled:
            by, role, when, ev = FILLED[i]
            row += [by, role, when, ev, 'Signed' if by else 'Pending']
            write_row(ws, i + 2, row)
        else:
            row += ['', '', None, '', 'Not reached']
            write_row(ws, i + 2, row)
            for col in (4, 5, 6, 7):
                ws.cell(row=i + 2, column=col).font = FILLIN
    dv = DataValidation(type='list', formula1='"Not reached,Pending,Signed,Waived"',
                        allow_blank=True)
    ws.add_data_validation(dv)
    dv.add('H2:H9')
    return ws


def read_me(wb):
    ws = wb.create_sheet('Read Me')
    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 94
    ws['A1'] = 'Migration Gate Sign-off Sheet'
    ws['A1'].font = H1
    lines = [
        ('What a gate is',
         'A stage you do not leave until somebody signs. Not a status update, not a meeting. '
         'A named person accepting that the stage is done.'),
        ('Why it matters',
         'Every argument late in a migration is about what was agreed earlier. This sheet is the '
         'answer to that argument, and it takes about a minute per stage to keep.'),
        ('', ''),
        ('HOW TO USE IT', ''),
        ('Fill in', 'Signed by, Role, Date signed, Evidence held, Status. They are the blue cells.'),
        ('Evidence held',
         'Where the proof lives, not a copy of it. "Email, saved to 01-scope" is enough. '
         'The point is that you can find it in six months.'),
        ('Status', 'Not reached, Pending, Signed, Waived. Waived is a real answer, and it is a '
                   'decision somebody made on purpose. Record who.'),
        ('The example tab', 'The same eight gates, filled in for a fictional engagement, so the '
                            'format is unambiguous.'),
        ('', ''),
        ('THE EIGHT STAGES', ''),
        ('In order',
         'Kickoff and scope. Profile the source. Map the fields. Clean and de-dupe. The dry run. '
         'User acceptance testing. Freeze, cutover and bridge. Hypercare and close.'),
        ('Written up',
         'Each stage, what to do in it and what its gate is, at '
         'michaelnocito.github.io/analyst-prep-kit'),
        ('', ''),
        ('THE REST OF THE TOOLKIT', ''),
        ('Nine more tabs',
         'This is one sheet from a set: the plan across all eight stages, an action log, change '
         'requests, field mapping, exceptions, reconciliation and a linkage check. Two workbooks, '
         'one blank and one worked through end to end.'),
        ('Smartsheet',
         'The full toolkit imports into Smartsheet: header on row 1, no merged cells, real dates '
         'and a predecessors column.'),
        ('', ''),
        ('This sheet is fictional in its example only. The eight stages are the real method.', ''),
    ]
    r = 3
    for label, text in lines:
        if label and not text:
            ws.cell(row=r, column=1, value=label).font = H2
        elif label:
            a = ws.cell(row=r, column=1, value=label); a.font = BODY_B; a.alignment = WRAP
            b = ws.cell(row=r, column=2, value=text); b.font = BODY; b.alignment = WRAP
        r += 1
    ws.cell(row=r + 1, column=1, value='Michael Nocito').font = SMALL


def build():
    wb = Workbook()
    wb.remove(wb.active)
    read_me(wb)
    gate_tab(wb, 'Gate Sign-off', filled=False)
    gate_tab(wb, 'Example — filled in', filled=True)
    os.makedirs(OUT, exist_ok=True)
    p = os.path.join(OUT, 'Migration-Gate-Sign-off-Sheet.xlsx')
    wb.save(p)
    return p


if __name__ == '__main__':
    print(build())
