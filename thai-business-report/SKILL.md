---
name: thai-business-report
description: Make a clean A4 Word (.docx) report, such as a financial summary, business review or executive brief, in Thai or English. Use whenever the user asks for a report, summary document or Word file built from numbers or findings.
---

# Thai business report

Build the report from a JSON spec with `scripts/build_report.py`. The script owns the look:
A4 page, one Thai-capable font for every script, a title block, a row of key numbers, section
headings, tables with a colored header, striped rows and right-aligned numbers, and page numbers.
Do not style the document yourself and do not use another library.

## Steps

1. Get the facts first. Search the Space's knowledge (and any files the user gave) for the
   source, and use only numbers you found. Never invent figures.
2. Check the arithmetic before writing: totals add up, margins and changes match the numbers,
   the balance sheet balances. Fix or flag anything that does not.
3. Write the spec as JSON (shape below). Read `templates/financial-summary.json` with
   `skill_read` (file param), copy its shape and replace the content. Keep it to one or two pages: 3 to 4 key numbers, 3 to 5 bullets of findings, then
   the tables that back them.
4. Read `scripts/build_report.py` with `skill_read` (file param), save it unchanged to your
   computer as `build_report.py`, then run it:

   ```
   pip install python-docx   # only if the import fails
   python3 build_report.py spec.json report.docx
   ```

   Add `--font "Leelawadee UI"` or `--font Sarabun` only if the user asks for that font;
   the default, Tahoma, is on every Windows and Mac computer and covers Thai.
5. Send the .docx. In chat, give the three most important findings in one short paragraph.

## Spec

- `eyebrow`: short label above the title, e.g. "รายงานสรุปผลการเงิน".
- `title`: the company or subject. `subtitle`: period and audience. `meta`: units and source.
- `kpis`: list of `{label, value, change}`. `change` starting with `+` shows green, `-` red.
- `sections`: list of `{heading, content}`. Each content item is one of:
  - `{"type": "text", "text": "..."}`
  - `{"type": "bullets", "items": ["**Bold lead** rest of the line", ...]}`
  - `{"type": "table", "columns": [...], "rows": [[...]], "bold_rows": [row indexes],
    "change_cols": [column indexes colored by sign], "first_col_ratio": 0.42, "note": "..."}`
  - `{"type": "kpis", "items": [...]}`
- `source`: one line naming where the numbers came from. `footer`: short text on every page.

## Writing

- Use standard Thai accounting terms: รายได้, ต้นทุนขาย, กำไรขั้นต้น, ค่าใช้จ่ายในการขายและบริหาร,
  กำไรจากการดำเนินงาน, กำไรสุทธิ, งบแสดงฐานะการเงิน, ที่ดิน อาคารและอุปกรณ์, ส่วนของผู้ถือหุ้น.
- Put the unit once in `meta` (e.g. ล้านบาท) instead of in every heading.
- Each bullet leads with the finding in bold, then the reason.
- Keep row labels short so they fit on one line.
