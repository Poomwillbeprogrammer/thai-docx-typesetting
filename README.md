# thai-docx-typesetting

Agent Skill & CLI tool to fix Thai word wrapping, awkward spacing gaps, `Justify` alignment, missing `th-TH` proofing language tags, and Complex Scripts font mismatches (e.g., `TH SarabunPSK 16pt`) in Microsoft Word (`.docx`) files using `pythainlp` Zero-Width Space (`U+200B`) insertion.

## Why?

Thai has no spaces between words. When a `.docx` file mixes Thai with English terms, numbers, or citations:
- **`Thai Distributed`** stretches letters and gaps awkwardly across lines.
- **`Justify`** leaves wide holes when Thai phrases wrap as giant unbroken blocks.
- **`Align Left`** leaves ragged half-empty lines or breaks mid-word (e.g., `เป็|น`).
- Changing the font in Word sometimes leaves Thai (`w:cs`) stuck on an old fallback font.

## What This Skill Does

- Inserts **Zero-Width Space (`\u200b`)** at real Thai word boundaries via `pythainlp` (`newmm`) — **never** touching English words, numbers, URLs, DOIs, or hyperlink runs.
- Idempotent: strips existing `\u200b` before re-tokenizing so repeated runs never double-insert.
- Applies `--font` and `--size` across **all 4 OOXML script slots** (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`) plus both `w:sz` and `w:szCs`.
- Adds `w:lang w:val="en-US" w:bidi="th-TH"` on the `Normal` style and runs.
- Collapses duplicate ASCII spaces and converts `thaiDistribute` to standard `both` (`Justify`).

## Install as an Agent Skill

Clone into your global skills directory:

```powershell
git clone https://github.com/Poomwillbeprogrammer/thai-docx-typesetting.git "$env:USERPROFILE\.gemini\config\skills\thai-docx-typesetting"
```

Install Python dependencies into an isolated venv:

```powershell
$skillVenv = "$env:USERPROFILE\.gemini\config\skills\thai-docx-typesetting\.venv"
python -m venv $skillVenv
& "$skillVenv\Scripts\pip.exe" install python-docx pythainlp
```

## CLI Usage

```powershell
# Basic: fix Thai wrapping, save as <name>_fixed.docx
python scripts/fix_thai_docx.py "path/to/file.docx"

# Force standard Thai academic font & size (TH SarabunPSK 16pt) + Justify
python scripts/fix_thai_docx.py "path/to/file.docx" --font "TH SarabunPSK" --size 16 --justify

# Overwrite in place (make sure the file is closed in Word first)
python scripts/fix_thai_docx.py "path/to/file.docx" --font "TH SarabunPSK" --size 16 --justify --in-place
```

## Repository Structure

```text
thai-docx-typesetting/
├── SKILL.md
├── README.md
├── .gitignore
└── scripts/
    └── fix_thai_docx.py
```

## License

MIT
