---
name: office
description: "Use this, not the docx, xlsx, pptx or pdf skill, to change Word files, workbooks, decks and PDFs that already exist (.docx, .xlsx, .pptx, .pdf), or to make a new Word file, workbook or deck: edit, fix, tidy, update, fill in or review a document, add rows, sheets, formulas or charts to a workbook, comment, accept or reject tracked changes, fill in a PDF form, put notes or stamps on it. Call this skill and `ao open` on the file (`ao new` for a new one) in one message (without ao on the PATH: `sh <this skill's folder>/scripts/ao`). It edits the file in place and keeps all you did not change: Word with tracked changes when the file tracks them or the user asks, a workbook with every formula worked out again, a PDF with its signatures kept, an unsigned one written whole when a save replaces something. It lays the file out as plain text files that you edit with your own tools, then one command writes the file and proves what changed. Not for making a PDF from nothing, nor for changing a PDF's printed text."
license: Apache-2.0
---

Without ao on the PATH: `sh "<this skill's folder>/scripts/ao"`. Change the file through ao; if no line makes a needed change, save, make it keeping the file valid, then `ao open` and `ao look`.

1. `ao open` lays the file out in `<file>.ao/`; read its guide whole.
   New file: `ao new "<new>.docx"` (`--like "<file>"` for its look), `.xlsx` or `.pptx`.
2. Edit the folder with your own tools and `ao save "<file>"` as the open says.
3. Fix each line a receipt names and save again; `ao undo` takes a save back.
4. After a layout change, see what `ao look "<file>"` draws.
5. `ao close "<file>"` in the last save's message, after its reads, removes the folder.

The document's facts and rules hold unless the request overrides them; new text takes its terms, spelling, register and names for people, dates and things. Add no figure or value a source lacks; keep its qualifiers in prose, a text field or reply, and give a field or number cell the plain number. Each new holder, debtor or payee in a table gets its own row unless asked to group. Finish and check the change, unasked: all the request and its use need, old faults too, the likeliest way if unsure; update what it makes untrue, logs too; drop what only the old version needed, not what it asks to keep: say it looks stale. Leave the user only what the request and file leave open, in your reply and a comment or note there. Lead a like-for-like reply with the adjusted figure; label raw ones raw. Say plainly what changed; name no tool.
