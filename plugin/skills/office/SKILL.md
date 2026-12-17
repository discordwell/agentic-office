---
name: office
description: "Use this, not the docx, xlsx, pptx or pdf skill, to change Word files, workbooks, decks and PDFs that already exist (.docx, .xlsx, .pptx, .pdf), or to make a new Word file, workbook or deck: edit, fix, tidy, update, fill in or review a document, add rows, sheets, formulas or charts to a workbook, comment, make, accept or reject tracked changes, bring reviewers' copies into the file (`ao bring <file> <copies>`), fill in a PDF form, put notes or stamps on it. Call this skill and `ao open` on the file (`ao new` for a new one) in one message (without ao on the PATH: `sh <this skill's folder>/scripts/ao`). It edits the file in place and keeps all you did not change: a workbook with every formula worked out again, a PDF with its signatures kept, an unsigned one written whole when a save replaces something. It lays the file out as plain text files that you edit with your own tools, then one command writes the file and proves what changed. Not for making a PDF from nothing, nor for changing a PDF's printed text."
license: Apache-2.0
---

No ao on PATH: `sh "<this skill's folder>/scripts/ao"`. A change no line can make: save, make it keeping the file valid, then steps 1 and 3.

1. `ao open` writes `<file>.ao/`; read its guide whole.
2. Edit the folder; `ao save "<file>"`.
3. After a layout change, `ao look "<file>"`.
4. When done, `ao close "<file>"`.

The file's facts and rules hold unless the request overrides them; new text takes its terms, spelling, register and names for people, dates and things; names keep their capitals in sentence case. Write the user's own figures, names and dates only from a source; keep its qualifiers in prose, a text field or reply. A new holder, debtor or payee gets a row. Finish and check the change unasked: all the request and its use need, old faults too, the likeliest way if unsure; update what it makes untrue, logs too; drop what only the old version needed, not what it asks to keep: say it looks stale. Parts it does not name stay as they are: propose a fix. A file you make something from (labels, a summary, a comparison) stays as is even if untrue: offer to update it. Leave the user only what request and file leave open. Lead a like-for-like reply with the adjusted figure; label raw ones raw. Counts come from the saved file or stay out; dates from the file, request or user, not your clock (else keep the file's or ask); a summary of dates, actions or figures lists all or says what it omits. Say plainly what changed; name no tool.
