"""
Build the shareable PDF of the toolkit.

The workbook is the tool. This is the leave-behind for application forms that
only take one attachment: page 1 stands alone as the summary, the rest shows
every tab so nobody has to take the method on faith.

    python build_pdf.py

Writes dist/Data-Migration-Toolkit.pdf
"""

import os
import re
from datetime import datetime

import openpyxl
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (BaseDocTemplate, Frame, PageTemplate, Paragraph,
                                Spacer, Table, TableStyle, PageBreak, KeepTogether)

HERE = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(HERE, 'dist')
SRC = os.path.join(DIST, 'Data-Migration-Toolkit-WORKED-EXAMPLE.xlsx')
OUT = os.environ.get('TOOLKIT_PDF_OUT') or os.path.join(DIST, 'Data-Migration-Toolkit.pdf')

# House style, matching the workbook.
INK = colors.HexColor('#1C1C1E')
ACCENT = colors.HexColor('#2F5FD0')
MUTED = colors.HexColor('#6B6B70')
RULE = colors.HexColor('#D8D8DE')
BAND = colors.HexColor('#E8EEFB')
GATE = colors.HexColor('#FDF6E3')
ZEBRA = colors.HexColor('#FAFAFB')

PAGE = landscape(letter)
MARGIN = 0.5 * inch

OWNER = 'Michael Nocito'
CONTACT = 'hello.michaelnocito@gmail.com  ·  856-375-4371  ·  michaelnocito.github.io'


def style(name, size, leading=None, color=INK, bold=False, space_after=0,
          space_before=0):
    return ParagraphStyle(
        name,
        fontName='Helvetica-Bold' if bold else 'Helvetica',
        fontSize=size,
        leading=leading or size * 1.35,
        textColor=color,
        spaceAfter=space_after,
        spaceBefore=space_before,
        alignment=TA_LEFT,
    )


H1 = style('h1', 26, 30, INK, True, 4)
SUB = style('sub', 12, 17, MUTED, False, 18)
H2 = style('h2', 15, 19, ACCENT, True, 4, 14)
LEDE = style('lede', 10.5, 15, INK, False, 10)
BODY = style('body', 9.5, 13, INK)
SMALL = style('small', 8, 11, MUTED)
CELL = style('cell', 7.4, 9.4, INK)
CELL_B = style('cellb', 7.4, 9.4, INK, True)
HEADCELL = style('headcell', 7.4, 9.4, colors.white, True)
GATENUM = style('gatenum', 10, 14, ACCENT, True)


def clean(v):
    """Excel cell to display string."""
    if v is None:
        return ''
    if isinstance(v, datetime):
        return v.strftime('%d %b')
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return f'{v:,.2f}'
    return str(v).replace('–', '-').replace('—', '-')


def pct(v):
    try:
        return f'{round(float(v) * 100)}%'
    except (TypeError, ValueError):
        return clean(v)


def decorate(canvas, doc):
    canvas.saveState()
    w, h = PAGE
    canvas.setStrokeColor(RULE)
    canvas.setLineWidth(0.5)
    canvas.line(MARGIN, MARGIN + 20, w - MARGIN, MARGIN + 20)
    canvas.setFont('Helvetica', 7.5)
    canvas.setFillColor(MUTED)
    canvas.drawString(MARGIN, MARGIN + 8,
                      'The Data Migration Toolkit  ·  worked example  ·  '
                      'client, systems and numbers are fictional')
    canvas.drawRightString(w - MARGIN, MARGIN + 8, f'{OWNER}   ·   page {doc.page}')
    canvas.restoreState()


# --------------------------------------------------------------------------
# Page 1 — stands on its own
# --------------------------------------------------------------------------

GATES = [
    ('1', 'Scope signed off',
     'Nothing else starts until this exists.'),
    ('2', 'Profiling report accepted',
     'The client has seen the true state of their data before anyone promises a date.'),
    ('3', 'Mapping signed off, version frozen',
     'The signed copy is kept separate from the working copy.'),
    ('4', 'Exception list closed or accepted',
     'An open exception is a decision, not an oversight.'),
    ('5', 'Clean reconciliation in the dry run',
     'Issues are documented, not quietly fixed.'),
    ('6', 'Client signs off UAT',
     'Written sign-off, from the people who actually tested.'),
    ('7', 'Go-live accepted',
     'Numbers are compared together, on the same call.'),
    ('8', 'Project closed, handoff accepted',
     'Support owns it knowingly.'),
]

CONTENTS = [
    ('Migration Plan', '57 tasks across 8 stages, with owners, dates and predecessors'),
    ('Overview', 'live percent complete by stage, driven off the plan'),
    ('Field Mapping', 'source field, target field, transformation rule, who signed it'),
    ('Exception Sheet', 'every record that could not go as-is, and the client decision on it'),
    ('Action Log', 'what was raised, by whom, when it is due, how it closed'),
    ('Change Requests', 'the ask, whether it was in signed scope, the cost, the decision'),
    ('Reconciliation', 'source count against target count, per object, pass or fail'),
    ('Linkage Check', 'proof that migrated documents still tie to a client record'),
    ('Gate Sign-off', 'the eight gates, who signed each one, and where the evidence is held'),
]


def cover():
    out = [
        Paragraph('Running a data migration on gates', H1),
        Paragraph('How I plan, track and close a migration, shown on a full worked '
                  'engagement.', SUB),
        Paragraph(
            'Migrations rarely fail on the data. They fail at the handoffs. A mapping '
            'gets changed after it was approved and nobody reissues it. A client signs '
            'off on a test they never ran. Support inherits the project on go-live day '
            'and finds out what they own a week later.', LEDE),
        Paragraph(
            'So I put a gate at each handoff. Eight stages, eight gates, and nothing '
            'downstream starts until the gate behind it is signed.', LEDE),
        Spacer(1, 6),
    ]

    rows = []
    for num, title, why in GATES:
        rows.append([
            Paragraph(num, GATENUM),
            Paragraph(title, CELL_B),
            Paragraph(why, CELL),
        ])
    gate_tbl = Table(rows, colWidths=[0.28 * inch, 2.15 * inch, 3.0 * inch])
    gate_tbl.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('LINEBELOW', (0, 0), (-1, -2), 0.4, RULE),
    ]))

    crows = [[Paragraph(t, CELL_B), Paragraph(d, CELL)] for t, d in CONTENTS]
    cont_tbl = Table(crows, colWidths=[1.15 * inch, 3.0 * inch])
    cont_tbl.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 0), (-1, -1), 3.5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3.5),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('LINEBELOW', (0, 0), (-1, -2), 0.4, RULE),
    ]))

    left = [Paragraph('The eight gates', H2), gate_tbl]
    right = [
        Paragraph('What the following pages show', H2),
        cont_tbl,
        Spacer(1, 10),
        Paragraph(
            'The engagement shown is invented. Northwind Care Services moving from '
            'CareTrack 4.2 to the Meridian Care Platform. Every client, system, '
            'identifier and number is fictional, and owners are listed as roles rather '
            'than names, so this describes a method and not anyone’s engagement.',
            SMALL),
        Spacer(1, 8),
        Paragraph(f'{OWNER}<br/>{CONTACT}', BODY),
    ]

    cols = Table([[left, right]], colWidths=[5.6 * inch, 4.4 * inch])
    cols.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (0, 0), 0),
        ('RIGHTPADDING', (0, 0), (0, 0), 22),
        ('LEFTPADDING', (1, 0), (1, 0), 0),
    ]))
    out.append(cols)
    return out


# --------------------------------------------------------------------------
# Tab pages
# --------------------------------------------------------------------------

def grid(header, rows, widths, bands=(), gates=()):
    data = [[Paragraph(h, HEADCELL) for h in header]]
    for r in rows:
        data.append([Paragraph(c, CELL) for c in r])

    t = Table(data, colWidths=widths, repeatRows=1)
    cmds = [
        ('BACKGROUND', (0, 0), (-1, 0), ACCENT),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('GRID', (0, 0), (-1, -1), 0.4, RULE),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 3.5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 3.5),
    ]
    for i in range(1, len(data)):
        if i in bands:
            cmds.append(('BACKGROUND', (0, i), (-1, i), BAND))
            cmds.append(('SPAN', (0, i), (-1, i)))
        elif i in gates:
            cmds.append(('BACKGROUND', (0, i), (-1, i), GATE))
        elif i % 2 == 0:
            cmds.append(('BACKGROUND', (0, i), (-1, i), ZEBRA))
    t.setStyle(TableStyle(cmds))
    return t


def section(title, note=None):
    out = [Paragraph(title, H2)]
    if note:
        out.append(Paragraph(note, SMALL))
    out.append(Spacer(1, 6))
    return out


def plan_pages(wb):
    ws = wb['Migration Plan']
    rows, bands, gates = [], set(), set()
    i = 0
    for r in ws.iter_rows(min_row=2, values_only=True):
        tid, name = clean(r[1]), clean(r[2])
        if not tid and not name:
            continue
        i += 1
        if not r[4]:  # phase band: no owner
            rows.append([name, '', '', '', '', '', ''])
            bands.add(i)
            continue
        if name.upper().startswith('GATE'):
            gates.add(i)
        rows.append([
            tid, name, clean(r[4]), clean(r[5]), pct(r[6]),
            f'{clean(r[7])} to {clean(r[8])}'.strip(' to'),
            clean(r[11]),
        ])

    out = section(
        'Migration Plan',
        'The full task list. Gate rows are shaded. In the workbook this tab carries a '
        'Predecessors column of row numbers and imports straight into Smartsheet.')
    out.append(grid(
        ['ID', 'Task', 'Owner', 'Status', '%', 'Dates', 'Deliverable / Gate'],
        rows,
        [w * inch for w in (0.34, 2.5, 1.02, 0.6, 0.42, 0.92, 4.2)],
        bands, gates))
    return out


def tab(wb, name, widths, title=None, note=None, skip_cols=(), stop_blank=True):
    ws = wb[name]
    all_rows = list(ws.iter_rows(values_only=True))
    header = [clean(c) for j, c in enumerate(all_rows[0]) if j not in skip_cols]
    rows, tail = [], []
    for r in all_rows[1:]:
        cells = [clean(c) for j, c in enumerate(r) if j not in skip_cols]
        if not any(cells):
            stop_blank and tail.append('')
            continue
        if tail is not None and len(cells) and not any(cells[1:]):
            tail.append(cells[0])
            continue
        rows.append(cells)
    out = section(title or name, note)
    out.append(grid(header, rows, [w * inch for w in widths]))
    for t in [x for x in tail if x]:
        out.append(Spacer(1, 5))
        out.append(Paragraph(t, SMALL))
    return out


def progress(wb, formulas):
    """Percent complete per stage, computed the same way the Overview formulas do.

    openpyxl writes the formula but no cached result, so a workbook that has
    never been opened in Excel reads back as None and the whole block vanishes
    from the PDF. Read the task ID prefix out of each formula and count the
    plan rows here, so the numbers still come from one place: the plan.
    """
    plan = list(wb['Migration Plan'].iter_rows(values_only=True))[1:]
    ids = [(str(r[1] or ''), str(r[5] or '')) for r in plan]
    done_all = [s for _, s in ids if s]

    out = []
    for row in formulas['Overview'].iter_rows(min_row=13, values_only=False):
        label, cell = row[0].value, row[1].value
        if not label or cell is None:
            continue
        m = re.search(r'\$B\$\d+:\$B\$\d+,"([^"]+)\*"', str(cell))
        if m:
            pre = m.group(1)
            hit = [s for i, s in ids if i.startswith(pre)]
            share = len([s for s in hit if s == 'Done']) / len(hit) if hit else 0
        else:
            share = len([s for s in done_all if s == 'Done']) / len(done_all) if done_all else 0
        out.append([clean(label), pct(share)])
    return out


def overview(wb, formulas):
    ws = wb['Overview']
    rows = list(ws.iter_rows(values_only=True))
    facts = [[clean(r[0]), clean(r[1])] for r in rows[2:9] if r[0]]
    prog = progress(wb, formulas)

    ft = Table([[Paragraph(a, CELL_B), Paragraph(b, CELL)] for a, b in facts],
               colWidths=[1.1 * inch, 2.6 * inch])
    ft.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('TOPPADDING', (0, 0), (-1, -1), 3.5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3.5),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('LINEBELOW', (0, 0), (-1, -2), 0.4, RULE),
    ]))

    pt = grid(['Stage', '% done'], prog, [3.1 * inch, 0.8 * inch])

    cols = Table([[[Paragraph('The engagement', H2), ft],
                   [Paragraph('Progress by stage', H2), pt]]],
                 colWidths=[4.3 * inch, 4.6 * inch])
    cols.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (0, 0), 30),
    ]))
    return [Paragraph('Overview', H2),
            Paragraph('Percent complete is computed off the plan tab, so the tracker '
                      'cannot drift from the task list.', SMALL),
            Spacer(1, 8), cols]


def build():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    formulas = openpyxl.load_workbook(SRC, data_only=False)

    story = cover()
    story.append(PageBreak())
    story += overview(wb, formulas)
    story.append(PageBreak())
    story += plan_pages(wb)
    story.append(PageBreak())
    story += tab(wb, 'Field Mapping', [1.0, 1.0, 1.25, 3.5, 0.55, 0.75, 1.05, 0.7],
                 note='Frozen at gate 3. The signed copy is kept apart from the '
                      'working copy so a later edit cannot pass as approved.')
    story.append(Spacer(1, 16))
    story += tab(wb, 'Exception Sheet', [0.62, 1.15, 0.85, 2.0, 0.6, 3.1, 0.7, 0.78],
                 note='Every record that could not go across as-is, and the decision '
                      'the client made on it.')
    story.append(PageBreak())
    story += tab(wb, 'Action Log', [0.55, 0.6, 1.0, 0.62, 2.7, 1.0, 0.6, 0.6, 2.63],
                 note='Raised, owned, dated, closed.')
    story.append(Spacer(1, 16))
    story += tab(wb, 'Change Requests', [0.5, 0.6, 0.95, 2.3, 0.62, 0.85, 0.8, 2.3, 0.75, 0.63],
                 note='The scope question, answered on paper each time it comes up.')
    story.append(PageBreak())
    story += tab(wb, 'Reconciliation', [1.85, 0.85, 0.85, 0.7, 0.6, 0.95, 3.5],
                 note='Run before the load and again after cutover. Same checks, '
                      'both times.')
    story.append(Spacer(1, 16))
    story += tab(wb, 'Linkage Check', [0.85, 1.05, 1.5, 1.0, 1.2, 1.6],
                 skip_cols=(5,),
                 note='A count matching is not proof. This checks that migrated '
                      'documents still tie to a client record that exists.')
    story.append(Spacer(1, 16))
    story += tab(wb, 'Gate Sign-off', [0.4, 1.85, 3.4, 0.75, 0.85, 0.6, 1.9],
                 note='The eight gates, who signed, and where the evidence sits.')

    doc = BaseDocTemplate(
        OUT, pagesize=PAGE,
        leftMargin=MARGIN, rightMargin=MARGIN,
        topMargin=0.45 * inch, bottomMargin=0.62 * inch,
        title='The Data Migration Toolkit',
        author=OWNER,
        subject='How I plan, track and close a data migration',
    )
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id='f')
    doc.addPageTemplates([PageTemplate(id='all', frames=[frame], onPage=decorate)])
    doc.build(story)
    print('wrote', OUT)


if __name__ == '__main__':
    build()
