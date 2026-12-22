---
name: thai-business-report
description: Make a formal A4 Word (.docx) report that reads like a Thai company's own, such as an annual report to the board, a financial summary or a business review. Use whenever the user asks for a report, summary document or Word file built from numbers or findings.
---

# Thai business report

Build the report from a JSON spec with `scripts/build_report.py`. The script owns the look, and
it is the look of a report a Thai finance team types in Word: TH Sarabun New 16 pt, margins of
3 cm left and 2 cm right, a centered title block, plain numbered headings, paragraphs with a
first-line indent, black-ruled tables with a grey header row, page numbers as `- 2 -` at the
top, and an optional signature block. No color, no cards, no icons. Do not style the document
yourself and do not use another library.

## Steps

1. Get the facts first. Search the Space's knowledge (and any files the user gave) for the
   source, and use only numbers you found. Never invent figures.
2. Check the arithmetic before writing: totals add up, margins and changes match the numbers,
   the balance sheet balances. Fix or flag anything that does not.
3. Write the spec as JSON (shape below). Read `templates/financial-summary.json` with
   `skill_read` (file param), copy its shape and replace the content. Write it as several small
   files, never one long one, because a long tool call gets cut off: `1.json` with `title` and the
   other top fields, then one file per one or two sections as `{"sections": [...]}`, and a last
   one with `source` and `signature`.
4. Download the script to your computer and run it. Do not read it or type it out:

   ```
   curl -fsSLO https://raw.githubusercontent.com/zunzureal/ngent-skills/main/thai-business-report/scripts/build_report.py
   pip install python-docx   # only if the import fails
   python3 build_report.py 1.json 2.json 3.json report.docx
   ```

   Only if the download fails, read `scripts/build_report.py` with `skill_read` (file param) and
   save it unchanged in parts of about 100 lines, appending each part with its own command.

   Add `--font "Angsana New"` or another font only if the user asks for it.
5. Read the finished text once against the writing rules below and fix what breaks them.
6. Send the .docx. In chat, give the three most important findings in one short paragraph.

## Spec

- `title`: the company's full Thai name, e.g. "บริษัท ตัวอย่าง จำกัด".
- `eyebrow`: the report's name, e.g. "รายงานผลการดำเนินงานประจำปี 2568".
- `subtitle`: who it is for. `meta`: the unit, e.g. "(หน่วย: ล้านบาท เว้นแต่ระบุเป็นอย่างอื่น)".
- `memo` (optional, for a memo to a person or committee): `{subject, to, attachments}`, shown as
  เรื่อง, เรียน and สิ่งที่ส่งมาด้วย.
- `sections`: list of `{heading, content}`. Each content item is one of:
  - `{"type": "text", "text": "..."}`: a paragraph. Also use it for a subheading such as "2.1 งบกำไรขาดทุน".
  - `{"type": "numbered", "items": [...]}`: shown as (1), (2), (3). Use for proposals or steps.
  - `{"type": "bullets", "items": [...]}`: shown with a dash. Use rarely.
  - `{"type": "table", "columns": [...], "rows": [[...]], "bold_rows": [row indexes],
    "first_col_ratio": 0.42, "note": "..."}`
- `source`: one line naming where the numbers came from.
- `signature` (optional): `{name, position, date}`.
- `author`: the department, stored in the file's properties.

## Writing

The reader is a Thai board member or manager. Write the way the company's own finance team
writes, not the way a chatbot summarizes.

- Write paragraphs. A section is two or three short paragraphs and, where numbers back them,
  a table. Use a list only for proposals, decisions or steps, numbered (1), (2), (3).
- Never start a line with a bold phrase followed by a dash or colon, and never use the em dash
  (—), arrows (→), the middle dot (·) or emoji. Join ideas with Thai connectives: เนื่องจาก,
  ทำให้, ขณะที่, ทั้งนี้, โดย.
- Write percentages as ร้อยละ 18.4 in paragraphs; `%` is fine inside tables.
- Use Thai, not English labels: ปี 2568 instead of FY2025, ไตรมาส 4 instead of Q4, เท่า instead
  of x. Keep an English term only where people use it as is, such as NPS.
- Use Buddhist-era years and Thai month names: 12 ธันวาคม 2568.
- Use standard Thai accounting terms: รายได้, ต้นทุนขาย, กำไรขั้นต้น, ค่าใช้จ่ายในการขายและบริหาร,
  กำไรจากการดำเนินงาน, กำไรสุทธิ, งบแสดงฐานะการเงิน, ที่ดิน อาคารและอุปกรณ์, ส่วนของผู้ถือหุ้น.
- State facts plainly. Leave out praise and filler such as แข็งแกร่ง, โดดเด่น, ขับเคลื่อน,
  สะท้อนให้เห็นว่า, ยืนยันว่า, อย่างมีนัยสำคัญ, and sections like "ความเชื่อมโยงระหว่างด้านต่าง ๆ".
  Say what happened, why, and what to do.
- Put the unit once in `meta` instead of in every heading. Keep row labels short.
- A report to the board ends with "จึงเรียนมาเพื่อโปรดพิจารณา" after the proposals, then the
  signature block.
- Proofread Thai spelling before sending.
