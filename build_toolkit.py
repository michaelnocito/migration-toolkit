"""
build_toolkit.py — builds the two Data Migration Toolkit workbooks.

    python build_toolkit.py

Outputs into dist/:
    Data-Migration-Toolkit-TEMPLATE.xlsx        blank, one example row per sheet
    Data-Migration-Toolkit-WORKED-EXAMPLE.xlsx  a full run, start to finish

Two rules shape every decision in here.

1. THE PLAN FOLLOWS THE ARTICLES. The task list is the eight stages from
   guides/data-migration-stages, not the five-step version that was in the
   original demo. Profiling, the dry run and UAT were missing from that file
   and each is a stage with its own gate.

2. THE PLAN TAB IMPORTS CLEANLY INTO SMARTSHEET. That means: header on row 1,
   no merged cells, no title rows, real dates, no formulas at all, and a
   Predecessors column holding row numbers. Smartsheet cannot import
   cross-sheet formulas, so the tabs that do carry formulas (Overview,
   Reconciliation, Linkage Check) are marked in the Read Me as Excel-only.

Names are fictional throughout. Owners are ROLES, not people, because the
buyer replaces them with their own team.
"""

import os
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dist')

# ── house style ────────────────────────────────────────────────────────────
FONT = 'Arial'
INK = '1C1C1E'
ACCENT = '2F5FD0'
MUTED = '6B6B70'

H1 = Font(name=FONT, size=16, bold=True, color=INK)
H2 = Font(name=FONT, size=11, bold=True, color=ACCENT)
HEAD = Font(name=FONT, size=10, bold=True, color='FFFFFF')
BODY = Font(name=FONT, size=10, color=INK)
BODY_B = Font(name=FONT, size=10, bold=True, color=INK)
SMALL = Font(name=FONT, size=9, color=MUTED)
FILLIN = Font(name=FONT, size=10, color='0000FF')

HEAD_FILL = PatternFill('solid', fgColor='2F5FD0')
PHASE_FILL = PatternFill('solid', fgColor='E8EEFB')
GATE_FILL = PatternFill('solid', fgColor='FDF6E3')
EXAMPLE_FILL = PatternFill('solid', fgColor='FFFDE7')

THIN = Side(style='thin', color='D8D8DE')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical='top', wrap_text=True)
TOP = Alignment(vertical='top')

# ── the fictional engagement ───────────────────────────────────────────────
CLIENT = 'Northwind Care Services'
LEGACY = 'CareTrack 4.2 (legacy)'
TARGET = 'Meridian Care Platform'
# Chosen so the worked example sits mid-cutover, with post-load reconciliation
# running and the go-live gate still open. That is the state worth showing.
KICKOFF = date(2026, 2, 23)

ROLES = {
    'lead': 'Migration Lead',
    'sales': 'Sales / Account',
    'cpm': 'Client PM',
    'cit': 'Client IT',
    'cdo': 'Client Data Owner',
    'sme': 'Client SMEs',
    'vendor': 'Scanning Vendor',
    'cs': 'Support / CS',
}

# ── the plan ───────────────────────────────────────────────────────────────
# (id, task, owner_key, duration_days, deliverable_or_gate, guide, is_gate)
PLAN = [
    ('1', 'Stage 1 — Kickoff and Scope', 'lead', 0, '', 'migration-kickoff-scope', False),
    ('1.1', 'Internal handoff from Sales', 'sales', 2, 'Scope, promises and stakeholders reviewed before the client sees you', 'migration-kickoff-scope', False),
    ('1.2', 'Client kickoff meeting', 'lead', 1, 'Agenda run in order; everyone knows who does what', 'migration-kickoff-scope', False),
    ('1.3', 'Ask the four questions', 'lead', 2, 'Success defined, contract signer known, data decision maker named, recovery plan agreed', 'migration-questions', False),
    ('1.4', 'Agree a single point of contact', 'cpm', 1, 'One name, not an address book', 'migration-kickoff-scope', False),
    ('1.5', 'Write the exclusion list', 'lead', 3, 'What is NOT moving, in writing', 'migration-kickoff-scope', False),
    ('1.6', 'Confirm source systems and access', 'cit', 3, 'Read access granted, export method proven', 'migration-kickoff-scope', False),
    ('1.7', 'Agree what happens to work created during the migration', 'cpm', 1, 'The gap is named before it opens', 'migration-cutover', False),
    ('1.8', 'GATE — scope signed off', 'cpm', 1, 'Signed scope. Nothing else starts until this exists.', 'migration-kickoff-scope', True),

    ('2', 'Stage 2 — Profile the Source', 'lead', 0, '', 'migration-profiling', False),
    ('2.1', 'Take the full initial export', 'cit', 2, 'Everything, not a sample', 'migration-profiling', False),
    ('2.2', 'Run the seven checks', 'lead', 5, 'Row counts, blanks, duplicates, formats, ranges, orphans, encoding', 'migration-profiling', False),
    ('2.3', 'Turn each finding into a decision', 'lead', 3, 'A finding with no decision is a finding you will meet again at cutover', 'migration-profiling', False),
    ('2.4', 'Re-plan where profiling changed the estimate', 'lead', 2, 'Revised plan, with the reason attached', 'migration-scope-creep', False),
    ('2.5', 'GATE — profiling report accepted', 'cpm', 1, 'Client has seen the true state of their data', 'migration-profiling', True),

    ('3', 'Stage 3 — Map the Fields', 'lead', 0, '', 'migration-field-mapping', False),
    ('3.1', 'Source to target mapping — records', 'lead', 8, 'Every field has a home, a rule and a reason', 'migration-field-mapping', False),
    ('3.2', 'Document and metadata mapping', 'lead', 4, 'Documents are data too', 'migration-field-mapping', False),
    ('3.3', 'Define the unique ID', 'lead', 3, 'One ID ties records and documents together', 'migration-field-mapping', False),
    ('3.4', 'Decide on fields with nowhere to go', 'cdo', 3, 'Each one: move, drop or park, decided by the client', 'migration-field-mapping', False),
    ('3.5', 'Client review of the map', 'cpm', 3, 'Walked through, not emailed and hoped for', 'migration-field-mapping', False),
    ('3.6', 'GATE — mapping signed off and version frozen', 'cpm', 1, 'The signed copy is kept separate from the working copy', 'migration-file-hygiene', True),

    ('4', 'Stage 4 — Clean and De-dupe', 'lead', 0, '', 'migration-cleaning', False),
    ('4.1', 'Write the cleaning rules', 'lead', 4, 'Rules, not one-off edits', 'migration-cleaning', False),
    ('4.2', 'Preview every rule before applying it', 'lead', 3, 'Row counts before and after, every time', 'migration-cleaning', False),
    ('4.3', 'De-duplicate, deciding which record survives', 'lead', 4, 'The client decides the survivor, not the loader', 'migration-cleaning', False),
    ('4.4', 'Build the exception list', 'lead', 3, 'Everything a rule cannot fix', 'migration-cleaning', False),
    ('4.5', 'Client resolves exceptions', 'cdo', 6, 'Decisions logged against each exception', 'migration-cleaning', False),
    ('4.6', 'GATE — exception list closed or formally accepted', 'cpm', 1, 'Open exceptions are a decision, not an oversight', 'migration-cleaning', True),

    ('5', 'Stage 5 — The Dry Run', 'lead', 0, '', 'migration-dry-run', False),
    ('5.1', 'Load everything into the sandbox', 'lead', 4, 'The whole set. A sample proves nothing about volume.', 'migration-dry-run', False),
    ('5.2', 'Run the six checks', 'lead', 4, 'Counts, control totals, links, spot fidelity, processability, integration', 'migration-dry-run', False),
    ('5.3', 'Log every break and how the loader behaves', 'lead', 3, 'The loader log you will still be using next project', 'migration-dry-run', False),
    ('5.4', 'Fix, reload and re-check', 'lead', 5, 'Repeat until the reconciliation is clean', 'migration-dry-run', False),
    ('5.5', 'GATE — clean reconciliation in sandbox', 'lead', 1, 'Issues documented, not just fixed', 'migration-dry-run', True),

    ('6', 'Stage 6 — User Acceptance Testing', 'lead', 0, '', 'migration-uat', False),
    ('6.1', 'Choose testers who do the work daily', 'cpm', 2, 'Not managers. People who would notice.', 'migration-uat', False),
    ('6.2', 'Give testers a script and real scenarios', 'lead', 3, 'Ask a question, do not ask for a favour', 'migration-uat', False),
    ('6.3', 'Run the UAT sessions', 'sme', 5, 'Findings captured as they happen', 'migration-uat', False),
    ('6.4', 'Triage UAT findings', 'lead', 3, 'Fix, defer or explain, each one answered', 'migration-uat', False),
    ('6.5', 'GATE — client signs off UAT', 'cpm', 1, 'Written sign-off from the people who tested', 'migration-uat', True),

    ('7', 'Stage 7 — Freeze, Cutover and Bridge', 'lead', 0, '', 'migration-cutover', False),
    ('7.1', 'Agree and communicate the freeze window', 'cpm', 2, 'Everyone knows when the old system stops taking work', 'migration-cutover', False),
    ('7.2', 'Full cutover rehearsal, timed against the freeze window', 'lead', 3, 'The whole sequence run end to end, clock running. Proves it fits.', 'migration-cutover', False),
    ('7.3', 'Take the final delta export', 'cit', 1, 'Everything added since the initial export', 'migration-cutover', False),
    ('7.4', 'Go / no-go decision, with the fallback position named', 'cpm', 1, 'Who decides, on what evidence, and what happens if it is no', 'migration-cutover', False),
    ('7.5', 'Cutover, in order', 'lead', 2, 'Records, then documents, then links', 'migration-cutover', False),
    ('7.6', 'Bridge import', 'lead', 2, 'The gap closed, not left for later', 'migration-cutover', False),
    ('7.7', 'Post-load reconciliation', 'lead', 2, 'The same six checks as the dry run, on production', 'migration-cutover', False),
    ('7.8', 'GATE — go-live accepted', 'cpm', 1, 'Numbers match, client accepts, together', 'migration-cutover', True),

    ('8', 'Stage 8 — Hypercare and Close', 'lead', 0, '', 'migration-hypercare', False),
    ('8.1', 'Agree the hypercare window before you need it', 'cpm', 1, 'Length and route agreed in advance', 'migration-hypercare', False),
    ('8.2', 'Log and resolve what surfaces', 'lead', 15, 'The long tail, tracked not absorbed', 'migration-hypercare', False),
    ('8.3', 'Final reconciliation report', 'lead', 3, 'The proof the move was complete', 'migration-hypercare', False),
    ('8.4', 'Internal results readout', 'lead', 1, 'What went well, what to change next time', 'migration-hypercare', False),
    ('8.5', 'Handoff to Support', 'cs', 2, 'So it lands warmly, with context', 'migration-hypercare', False),
    ('8.6', 'GATE — project closed, handoff accepted', 'cs', 1, 'Support owns it now, knowingly', 'migration-hypercare', True),

    ('DD', 'Parallel — Document Digitization', 'vendor', 0, '', 'migration-field-mapping', False),
    ('DD.1', 'Audit paper volume, condition and scope', 'cdo', 5, 'How much paper, in what state', 'migration-field-mapping', False),
    ('DD.2', 'Select vendor and agree chain of custody', 'cpm', 8, 'Who holds the records, and how it is proven', 'migration-field-mapping', False),
    ('DD.3', 'Define indexing metadata to match the map', 'lead', 4, 'Index to the target fields, not to what is convenient', 'migration-field-mapping', False),
    ('DD.4', 'Scan, OCR, index and QA', 'vendor', 30, 'Digitized and indexed, ready to link', 'migration-field-mapping', False),
    ('DD.5', 'Day-forward scanning live at go-live', 'vendor', 1, 'New paper never becomes new backlog', 'migration-cutover', False),

    ('BF', 'Follow-on — Backfile (T plus 6 months)', 'vendor', 0, '', 'migration-hypercare', False),
    ('BF.1', 'Backfile scanning continues', 'vendor', 90, 'The historical paper, on contract', 'migration-hypercare', False),
    ('BF.2', 'Bridge import of historical documents', 'lead', 5, 'Loaded and linked by the same unique ID', 'migration-field-mapping', False),
    ('BF.3', 'Reconcile the backfile', 'lead', 3, 'Counts tie, no orphans', 'migration-pitfalls', False),
    ('BF.4', 'Decommission paper storage', 'cpm', 5, 'The reason the project was funded', 'migration-hypercare', False),
]


def business_days(start, n):
    """Add n business days to a date."""
    d, added = start, 0
    while added < max(n, 1):
        d += timedelta(days=1)
        if d.weekday() < 5:
            added += 1
    return d


def schedule():
    """Walk the plan and give every task a start and finish."""
    rows, cursor, phase = [], KICKOFF, ''
    starts = {}
    for tid, task, owner, dur, deliv, guide, gate in PLAN:
        if '.' not in tid:
            phase = task
            rows.append(dict(id=tid, task=task, owner='', dur=0, deliv='', guide=guide,
                             gate=False, phase=task, start=None, finish=None, parent=True))
            continue
        # Parallel workstreams run alongside, they do not queue behind stage 8.
        if tid.startswith('DD') and tid == 'DD.1':
            cursor = business_days(KICKOFF, 3)
        if tid.startswith('BF') and tid == 'BF.1':
            cursor = starts.get('8.6', cursor)
        start = business_days(cursor, 1)
        finish = business_days(start, dur - 1) if dur > 1 else start
        starts[tid] = finish
        rows.append(dict(id=tid, task=task, owner=ROLES[owner], dur=dur, deliv=deliv,
                         guide=guide, gate=gate, phase=phase, start=start, finish=finish,
                         parent=False))
        cursor = finish
    return rows


def style_header(ws, headers, widths):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font, c.fill, c.border = HEAD, HEAD_FILL, BORDER
        c.alignment = Alignment(vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = 'A2'


def write_row(ws, r, values, font=BODY, fill=None):
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=r, column=i, value=v)
        c.font, c.border, c.alignment = font, BORDER, WRAP
        if fill:
            c.fill = fill
        if isinstance(v, date):
            c.number_format = 'yyyy-mm-dd'
            c.alignment = TOP
