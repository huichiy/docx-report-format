---
name: docx-report-format
description: Audit and fix the formatting of a report .docx — tables and pictures past the margin, page breaks, captions, paragraph indents, broken references, pasted-content traces — without touching the text. Use right after creating or editing any .docx report, before handing it over, and whenever the user complains about Word/docx formatting.
---

# docx report format

Every fix is **format-only**: the text of the report stays identical, which `verify.py` proves. Scripts live in this skill's `scripts/` folder; run them with plain `python3` (on Windows: `py`, with `PYTHONUTF8=1` set so the ✅ marks print). lxml must be importable. Report to the user in their language.

## Steps

1. **Locate.** Find the .docx path. Check Word has released it: on macOS or Linux `lsof "<file>"` prints nothing; on Windows the PowerShell line `[IO.File]::Open("<file>", 'Open', 'ReadWrite', 'None').Close()` runs without a "being used by another process" error. A leftover `~$` lock file alone does not mean it is open. Note whether it is a **master** the user keeps editing in Word (a thesis, a long-running report). *Done when* the path is known, the file is free, and you know whether it is a master.

2. **Audit.** `python3 scripts/audit.py "<file>"`. It prints `kind` (`direct` = every paragraph formatted by hand, typical of Google Docs exports; `styled` = Word styles), one row per check, and the current **choices** with `uniform=True/False`. [`checks.md`](checks.md) explains each check id and its exceptions. *Done when* every row has a status and you have noted the three choices.

3. **Decide.** `fix.py` settles the three choices itself: a choice the file already makes uniformly is kept (stray paragraphs and cell sizes follow the majority), and a mixed one takes the default (caption **below** the table, body paragraphs **indent** with a 1.27 cm first line, table cells **left**). Your part is the user's word: a value the user named in this conversation goes in as `--caption`, `--para` or `--cell`, and wins. Objective checks (every ❌ row that is not one of the three choices) are always fixed, without asking. **Stop and ask the user** only for a styled master: show the audit list and ask which items to fix, using `scripts/preview.py` (see its `--help`) when a choice needs a picture. *Done when* you know which values, if any, the user named.

4. **Fix.** `python3 scripts/fix.py "<in>" "<out>"`, plus only the user's named values (and `--clear-direct` when the user asks for paragraphs to fall back to their styles). It prints `choices:` with each value and its source (given / file uniform / file mixed, default); keep that line for the hand-off. Write to a new file, `<stem> formatted.docx` beside the original unless the task names the target. When the target path already exists, move the old file into an archive folder first and say what moved.

5. **Verify.** `python3 scripts/verify.py "<in>" "<out>" --out-dir <temp dir>`. Read the contact sheet it prints, then open any page that looks off with `pdftoppm -png -r 70 -f N -l N`. Re-fix and re-verify until clean. *Done when* text ✅, validate ✅ (or skipped when the validator is absent), audit shows 0 failing checks (⚠️ rows may remain), and you have looked at every page.

6. **Hand off.** Give the new .docx and .pdf paths, the fixes grouped by check id, each choice with its source, and the ⚠️ rows left for the user, each with where it is and what to do in Word ([`checks.md`](checks.md), "Left for the user"). Writing signals are for the authors to rewrite in their own words.

## Boundaries

- The report's words, document properties (author, edit time, version history) and Word itself stay as they are: change the .docx file only while Word has it closed, and never drive the Word app.
- Writing signals (`connectors`, uniform paragraph lengths) are reported, never rewritten.
- In a styled document the styles own paragraph formatting; fixes there stay inside tables, page-break settings, picture sizes and pasted-content traces unless the user asks for `--clear-direct`.
