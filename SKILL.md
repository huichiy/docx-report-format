---
name: docx-report-format
description: Audit and fix the formatting of a report .docx — tables past the margin, shading, caption side, paragraph indents, empty paragraphs, pasted-content traces — without touching the text. Use right after creating or editing any .docx report, before handing it over, and whenever the user complains about Word/docx formatting.
---

# docx report format

Every fix is **format-only**: the text of the report stays identical, which `verify.py` proves. Scripts live in this skill's `scripts/` folder; run them with plain `python3` (lxml must be importable). Report to the user in their language.

## Steps

1. **Locate.** Find the .docx path. Check Word has released it: `lsof "<file>"` prints nothing (a leftover `~$` lock file alone does not mean it is open). Note whether it is a **master** the user keeps editing in Word (a thesis, a long-running report). *Done when* the path is known, the file is free, and you know whether it is a master.

2. **Audit.** `python3 scripts/audit.py "<file>"`. It prints `kind` (`direct` = every paragraph formatted by hand, typical of Google Docs exports; `styled` = Word styles), one row per check, and the current **choices** with `uniform=True/False`. [`checks.md`](checks.md) explains each check id and its exceptions. *Done when* every row has a status and you have noted the three choices.

3. **Decide.** For each choice, take the first rule that applies and record its source:
   - the user named a value in this conversation → use it
   - the file is already uniform → follow the file (`keep`)
   - the file is mixed → the default: caption **below** the table, body paragraphs **indent** (first line 1.27 cm), table cells **left**

   Objective checks (overflow, shading, borders, empty paragraphs, soft breaks, spaces, highlight, odd fonts) are always fixed, without asking. **Stop and ask the user** only for a styled master: show the audit list and ask which items to fix, using `scripts/preview.py` (see its `--help`) when a choice needs a picture. *Done when* every choice has a value and a source (user / file / default).

4. **Fix.** `python3 scripts/fix.py "<in>" "<out>" --mode <kind> --caption <c> --para <p> --cell <c>` (styled mode takes no `--para`; add `--clear-direct` only when the user asks for paragraphs to fall back to their styles). Write to a new file, `<stem> formatted.docx` beside the original unless the task names the target. When the target path already exists, move the old file into an archive folder first and say what moved.

5. **Verify.** `python3 scripts/verify.py "<in>" "<out>" --out-dir <temp dir>`. Read the contact sheet it prints, then open any page that looks off with `pdftoppm -png -r 70 -f N -l N`. Re-fix and re-verify until clean. *Done when* text ✅, validate ✅ (or skipped when the validator is absent), audit shows 0 failing checks (⚠️ rows may remain), and you have looked at every page.

6. **Hand off.** Give the new .docx and .pdf paths, the fixes grouped by check id, each choice with its source, and the ⚠️ rows left for the user (writing signals are for the authors to rewrite in their own words).

## Boundaries

- The report's words, document properties (author, edit time, version history) and Word itself stay as they are: change the .docx file only while Word has it closed, and never drive the Word app.
- Writing signals (`connectors`, uniform paragraph lengths) are reported, never rewritten.
- In a styled document the styles own paragraph formatting; fixes there stay inside tables unless the user asks for `--clear-direct`.
