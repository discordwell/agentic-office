---
name: office
description: "Use this, not the docx, xlsx, pptx or pdf skill, to change Word files, workbooks, decks and PDFs that already exist (.docx, .xlsx, .pptx, .pdf), or to make a new Word file or workbook: edit, fix, tidy, update, fill in or review a document, add rows, sheets, formulas or charts to a workbook, comment, accept or reject tracked changes, fill in a PDF form or put notes on it. It edits the file in place and keeps all you did not change: Word with tracked changes when the file tracks them or the user asks, a workbook with every formula worked out again, a PDF as one added revision that keeps its signatures. It lays the file out as plain text files that you edit with your own tools, then one command writes the file and proves what changed. In the message that loads this skill, also run `ao open` on the file: ao is on the PATH where this plugin is installed. Not for making a PDF from nothing, nor for changing a PDF's printed text."
license: Apache-2.0
---

Run `ao`, else `sh "<this skill's folder>/scripts/ao"` by its full path. Change the file through ao, which keeps the rest. Only a needed change no line can make goes another way: save, make it keeping the file valid, then run `ao open` and `ao look`.

1. `ao open "<file>"` lays it out as text in `<file>.ao/`, prints its guide and, if short, its files: read it whole, not them again.
   A new file, not this one changed: `ao new "<new>.docx" --like "<file>"` (look only) or `ao new "<new>.pptx"`.
2. Edit the folder's files with your own tools; scripts and scratch go in `work/` by the file.
3. `ao save "<file>"` writes the file; make a request's edits in one message ending with it.
4. Fix each line the receipt names and save again; `ao undo` takes a save back.
5. After a layout change, `ao look "<file>"` draws the pages: look at them.
6. Nothing is needed after the last save; `ao close "<file>"` in its message, after its reads, removes the folder.

The document's stated facts and rules hold unless the request overrides them. Unless the user says otherwise, finish the change in the file and check it: do all the request asks and its result needs to be right for its use, old faults too, the likeliest way if unsure; update every text it makes untrue, records of changes and status too; drop what belonged only to the earlier version. Offer only what goes beyond the request; leave the user only what neither it nor the file settles. Say plainly what changed and what you did outside ao.
