---
name: thai-docx-typesetting
description: Fixes Thai word wrapping, spacing gaps, Justify alignment, missing th-TH proofing language tags, and Complex Scripts font mismatches (e.g., TH SarabunPSK 16pt) in Microsoft Word (.docx) files using pythainlp Zero-Width Space (U+200B) insertion. Use when creating or fixing Thai/mixed Thai-English .docx reports, theses, or summaries where lines stretch awkwardly with Thai Distributed, break mid-word, or ignore font changes.
---

# Thai DOCX Typesetting Fix

Fixes the classic Microsoft Word / Google Docs / LibreOffice Thai wrapping bugs in `.docx` documents:
1. Inserts **Zero-Width Space (`\u200b`)** at real Thai word boundaries using `pythainlp` (`newmm`) so lines wrap cleanly without breaking mid-word.
2. Never inserts `\u200b` inside English words, numbers, URLs, DOIs, or hyperlink runs.
3. Applies font name and size to **all 4 OOXML script slots** (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`) plus `w:sz` and `w:szCs` so Thai and English stay visually matched.
4. Sets `w:lang w:val="en-US" w:bidi="th-TH"` on `Normal` style and runs so Word activates Thai language rules.
5. Collapses duplicate ASCII spaces and converts `thaiDistribute` → `both` (`Justify`) so mixed Thai-English lines fill cleanly edge-to-edge without stretched letter spacing.

## Usage

Run the bundled script using a Python environment that has `python-docx` and `pythainlp` installed (create an isolated venv if not already available — do **not** pollute the target project's `.venv`):

```powershell
# Basic: fix wrapping + keep existing fonts/sizes, save as <input>_fixed.docx
python "C:\Users\poomw\.gemini\config\skills\thai-docx-typesetting\scripts\fix_thai_docx.py" "path\to\file.docx"

# Force standard Thai academic font & size (TH SarabunPSK 16pt) + Justify
python "C:\Users\poomw\.gemini\config\skills\thai-docx-typesetting\scripts\fix_thai_docx.py" "path\to\file.docx" --font "TH SarabunPSK" --size 16 --justify

# Overwrite in place (only when the file is NOT open in Microsoft Word)
python "C:\Users\poomw\.gemini\config\skills\thai-docx-typesetting\scripts\fix_thai_docx.py" "path\to\file.docx" --font "TH SarabunPSK" --size 16 --justify --in-place
```

If `pythainlp` or `python-docx` is missing, bootstrap a dedicated venv once:

```powershell
$skillVenv = "$env:USERPROFILE\.gemini\config\skills\thai-docx-typesetting\.venv"
python -m venv $skillVenv
& "$skillVenv\Scripts\pip.exe" install python-docx pythainlp
```

## Guardrails

- **Never use `thaiDistribute`** on paragraphs containing English words, numbers, or citations — always use `both` (`Justify`) together with `\u200b` breaks.
- **Never insert `\u200b`** into hyperlinks, DOIs, URLs, code blocks, or email addresses.
- **Handle locked files safely:** if Microsoft Word holds a lock on the target `.docx` (`PermissionError`), write to a new `_fixed.docx` sibling file and ask the user to close the old tab before opening the new one.
- **Do not double-insert `\u200b`:** the script strips existing `\u200b` before re-tokenizing so repeated runs remain idempotent.
