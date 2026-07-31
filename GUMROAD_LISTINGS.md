# Migration toolkit — Gumroad listing copy

Source of truth for the two spreadsheet products. Companion to
`packs-internal/GUIDE_BOOKS_LISTINGS.md`, which covers the 13 PDF books.

Written against `packs-internal/PACK_BIBLE.md` Part 1: outcome first, contents
second, limits named.

**Status 2026-07-31: neither is created on Gumroad.** Blocked by the 10 per
rolling 24 hours creation cap. Ten products were created around 19:00 on
2026-07-30, so the window clears around 19:00 on 2026-07-31.

**These are spreadsheets, not PDFs.** Leave the e-publication for VAT switch
**off** for both. It goes on for the books only.

Files are built by `giveaway.py` and `build_toolkit.py` into `dist/`.

---

## 1. Migration Gate Sign-off Sheet — $0

Create this one first. Every link in every property points at it, and it is the
email capture: Gumroad takes the address at checkout and it lands in the
audience you can write to from the Emails tab.

| Field | Value |
|---|---|
| Product type | **Digital product**, not E-book |
| Name | Migration Gate Sign-off Sheet |
| Price | 0 |
| URL slug | `migration-gate-sign-off-sheet` |
| Call to action | Buy this |
| Category | Education |
| Tags | data migration, implementation, project management, smartsheet, excel |
| Pay what you want | off |
| Publish to Discover | off |
| E-publication for VAT | **off** |
| File to attach | `dist/Migration-Gate-Sign-off-Sheet.xlsx` |
| Cover / thumbnail | `dist/cover-*.png`, `dist/thumb-*.png` |

**Summary** (the one-liner under the title)

> The eight gates of a data migration: who signed each one, when, and what
> evidence you are holding.

**Description**

Every argument late in a migration is about what was agreed earlier. Somebody
says the exclusion list never included those records. Somebody else remembers
the field map differently. Nobody can produce the moment it was decided.

This is the sheet that answers that. Eight gates, one per stage, from kickoff
through hypercare. For each one: what is being signed, who signed it, their
role, the date, and where the evidence lives. It takes about a minute per stage
to keep.

Three tabs. How to use it, a blank sheet to fill in, and the same sheet filled
in end to end for a fictional engagement, so the format is unambiguous.

**What changes.** You stop relying on memory for the decisions that turn into
disputes, and you can find the proof in six months.

**What this is not.** It is not the whole toolkit. It is one sheet from a set of
ten, and the reconciliation tab, which is the sharper one, is in the paid
workbook. It is not project management software, and there is nothing to log
into. It is an .xlsx you download and keep.

It imports into Smartsheet: header on row 1, no merged cells, real dates.

**Receipt text**

> Thanks for picking this up. The Read Me tab is worth two minutes before you
> start, and the example tab shows the format filled in.
>
> Each of the eight stages is written up in full at
> michaelnocito.github.io/analyst-prep-kit

---

## 2. The Data Migration Toolkit — $39 (Mike to confirm)

⚠️ **Price is not confirmed.** $39 is the drafted figure, not a decision. It
sits just above The Data Migration Playbook at $29, which reads right: the book
is the method, the toolkit is the artefacts, and somebody who wants both is a
consultant with a company card.

| Field | Value |
|---|---|
| Product type | **Digital product**, not E-book |
| Name | The Data Migration Toolkit |
| Price | 39 |
| URL slug | `data-migration-toolkit` |
| Call to action | Buy this |
| Category | Education |
| Tags | data migration, implementation, consulting, smartsheet, project management |
| Pay what you want | off |
| Publish to Discover | off |
| E-publication for VAT | **off** |
| Files to attach | `dist/Data-Migration-Toolkit-TEMPLATE.xlsx` and `dist/Data-Migration-Toolkit-WORKED-EXAMPLE.xlsx` |
| Cover / thumbnail | `dist/cover-*.png`, `dist/thumb-*.png` |

**Summary**

> Ten tabs for running a data migration, blank and worked through end to end.

**Description**

You have run a migration before and you rebuilt the same tracking spreadsheet
from nothing to do it. Everybody does. The plan, the action log, the field map,
the exceptions list, the reconciliation.

This is that set, built once and properly. Ten tabs across the eight stages: the
plan, an action log, change requests, field mapping, exceptions, reconciliation,
a linkage check, and the gate sign-off sheet.

Two workbooks. One blank to start from, and one worked through end to end for a
fictional engagement, so you can see what a filled-in reconciliation is supposed
to look like rather than guessing at the format.

**What changes.** You start a migration with the paperwork already designed, and
the reconciliation catches a silent multiply before the client finds it.

**What it costs you.** These are working documents, not a system. You still have
to fill them in, and they assume you know what a migration is. The Data
Migration Playbook is the method that goes with them.

**What this is not.** Not software, not a template pack of pretty layouts, and
nothing to log into. Two .xlsx files you download and keep.

It imports into Smartsheet: header on row 1, no merged cells, real dates and a
predecessors column.

**Receipt text**

> Thanks. Start with the worked example rather than the blank one; the format is
> much faster to read than to describe.
>
> The eight stages, and what each gate is for, are written up at
> michaelnocito.github.io/analyst-prep-kit
