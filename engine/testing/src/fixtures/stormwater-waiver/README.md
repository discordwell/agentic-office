# PDF fixtures and goldens

The texts here are what the PDF renderers print for three PDF files, written by hand from the rules below.
`engine/contracts/src/pdf/golden.test.ts` holds the renderers to `read-fb.txt`, `mismatch.txt`, `font.txt` and
`../certified-notice/ask-8.txt`, and `engine/contracts/src/pdf-view/pdf-view.test.ts` holds them to `ask-1.txt`.

- `read-fb.txt`, `read-plain.txt`: `pdf_read {}` on the stormwater fee waiver form, in `fb` and in `plain`. The form
  has two pages and is certified at DocMDP 2. It is not in this tree.
- `../hearing-packet/Hearing packet 2026-14.pdf`: an 18-page packet. LibreOffice 24.2 exported it from a Word file,
  tagged and with a bookmark per heading, and two later revisions add the notes.
- `../hearing-packet/read-page-1.txt`: `pdf_read {"pages":"1"}` on the packet.
- `ask-1.txt`, `mismatch.txt`, `font.txt`, `../certified-notice/ask-8.txt`: receipts. Ten fields filled on the form;
  then "her wages changed to 1,450" with the wrong anchor (call 3); a name Helv cannot draw (call 2 of a fresh turn);
  and a fill of a notice certified at DocMDP 1 (call 2 of a fresh turn). The notice is not in this tree.
- `sign.py`, `read_signatures.py`: certify a form with pyHanko and a throwaway test root, and read a file's signatures
  back as JSON.

## Anchors

The texts' anchors are drawn with the service's `drawAnchor` (`engine/service/src/core/anchors/mint.ts`) from a
seeded entropy (5 for the form, 3 for the notice, 14 for the packet), in the order the PDF core mints them: every
field in `/Fields` order, depth first; then page by page, the page's text blocks in reading order, its form area when
the page holds fields, and its notes in `/Annots` order; then the bookmarks, depth first. A block is every block the
splitter finds, label lines included: `fb` folds the lines the label finder used into the page's form area, and
`plain` prints them.

## The rules the texts follow

- **The certification is its own field.** The clerk signs a visible signature field, so the form has 17 fields, two
  of them signatures.
- **Header.** `PDF "<name>" · draft n · <pages>, <sizes> · <write mode>`. Sizes: the most common page size, then
  `; pages a and b <size>` for each other size. Write mode: `your changes are added as one new revision;` then
  `every earlier byte is kept` on a signed file, or `one that replaces or removes something, or deletes pages, writes
  the file again` on an unsigned one.
- **text:** `real on pages ...` (pages as `a and b`, `a to b`, joined by `, ` and a last `and`). One scan: `page n is a
  scan with no text layer`; several: `scans with no text layer: a, b`. No render call: no image reaches the model. Then
  `blank: n`.
- **signatures:** `<kind> by "<signer>", <signing date> · covers revision r of n, the whole file · digest intact (trust
  is not checked here)`, then `allows: ... · forbids: ... · a redacted copy would be unsigned` indented two spaces. The
  families read `filling fields`, `notes and highlights`, `page changes`, `text changes`; a certification also allows
  `signing`. With no signature and no form: `signatures: none · every operation allowed · form: none`.
- **form:** `n fields (<count by kind>) · k required and empty · c calculated: x by the tools, y by a script not run
  here`, then `second layer: XFA data, b of f fillable fields bound, kept in step with each fill` indented.
- **also:** notes, bookmarks (`n bookmarks: "<title>", ...`, depth first, the first 12 quoted), the properties a
  viewer shows when the file sets any (`properties: Title "<title>"`, then Author, Subject, Keywords), attachments
  (`1 attachment "<name>"`, 1 KB = 1,000 bytes), tags (`not tagged`, or `tagged, n elements, <lang>`), scripts
  (`scripts: f field formats, c calculations, none run here`, or `no scripts`), then `n earlier revisions inside the
  file` when there are any. Encryption is named only on an encrypted file, so neither fixture's text names it.
- **hidden:** one line when the file has hidden facts: `white text on page 14, 38 characters` (characters with spaces).
- **A field line in fb:** `{anchor} "<label>" · <kind> · [read-only] · [<format> | <calculation>] · [required] · <value>
  · [<source>]`. Kind: `text`, `text, 2 lines` (a multiline widget whose height less 4 pt holds two lines at its /DA
  size times 1.15), `text, several lines` (three or more), `text in n boxes` (comb), `one of: <choices> (buttons | list
  | drop-down)`, `checkbox`, `signature`. Formats: `format 99-999-999`, `format (999) 999-9999`, `format mm/dd/yyyy`, `$
  with 2 decimals`. A calculated field prints its calculation in place of its format: `sum of 7a and 7b, computed by the
  tools` (sources by their label's item number), or `computed by a script this tool does not run`. Values: `empty`,
  `none chosen`, `not checked`, a choice by its shown text, `$0.00` as its format shows it, `not signed` and `only a
  person signs`, or `signed by "<signer>"`. Source: `label from the field's tooltip`, `label printed below the line`; a
  label from the print left, right or above prints none. A label the label finder marks not sure (its winner lies past
  half its rule's reach, or a rival is near) says `label uncertain` before its source, and after a page's last section
  one line says that the anchor names the field: `labels marked uncertain on page p: each anchor is exact, and a fill
  by anchor never depends on its label`. Six of this form's fields are marked so.
- **A field line in plain:** `{anchor} <full name> · <kind> · at x0, top to x1, bottom · <facts> · <value>`: the
  widget's display-space rectangle when the field has one widget, a radio's states (`/0, /1, /2`) and its state as
  value, and sources by anchor (`sum of {a} and {b}`). Fields by page, then top to bottom, then left to right.
- **Sections in fb:** `page n · <section title>`; plain prints `page n` alone.
- **A page line:** `page n · <size> · [scan · one image covers the page | blank] · [tagged] · [n fields] · [n notes]`.
  A label from /PageLabels would print as `label "x"` after the number; neither fixture has one.
- **A block line:** `{anchor} <kind>[ <tag>] · <place> · <text>`. A heading prints its tag (H1 to H6) in a tagged file.
  Place: the fifth of the page height (top, upper, middle, lower, bottom) that holds the block's top edge, and `to` the
  fifth of its bottom edge when they differ. A block's lines join with one space, a heading's with `·`. A table: `r rows
  × c columns · ` then rows joined by `·`, cells by `|`. A form area: its page's section titles joined by `·`, then `n
  fields`; its bottom edge is its lowest line or widget. Kinds and order are the block reader's: a line that opens with
  an item number is a list item, and the indented button words under "6." join its block; small print under the body,
  the `Form SW-12` line and the signature captions, is `other`; and page 2 reads column by column, its left column
  first, though a person reads the footer last.
- **A stamp line:** a line of text the page's content prints as a pagination artifact, as the packet's running footer
  is, is no block and has no anchor: `header`, `footer` or `stamp` by its place, a header or footer `running` when
  another page prints one there whose words differ at most in numbers, then the place (a corner, an edge's middle or
  `centre`) and its text. One at the top prints before the page's blocks, any other after.
- **Notes:** `{anchor} page n · note by "<author>", <date of /M> · on "<quote>" · "<text>"` in a full read's NOTES;
  under a page in a pages read, `note {anchor} by "<author>", <date> · on ... · ...`. A /Text note's `on` is the page
  text whose character boxes lie at least half inside its rectangle (each fixture's note rectangle covers its quote).
- **END:** `END read · complete · f of f fields · pages 1 to n of n · draft d`; a pages read that is not the whole file:
  `END read · page 1 of 18 · next: pdf_read {"pages":"2-18"} · draft 0`, the next call naming every page after it.
- **Receipts.** A field line: `{anchor} "<label>": <before> → <after as shown>`, then ` (2 lines)` for a multiline
  value, `, in 5 boxes` for a comb, and in brackets `<rule>: sent "<sent>"` for a repair and `stored <stored>` when the
  stored value differs from the shown, joined by `; `. Line breaks print as `/`. Then `history:` when the fill
  replaced a value the file held (ask 1's total, $0.00, worked out again), saying what the file keeps of it; on a
  signed file every earlier revision. Then `computed:`, `not computed:`
  with the fields its script reads, `second layer:`, `read back:` with the fonts drawn in, `signature:`, `proven
  unchanged:`, the turn line and END. Each field gets its own line.
- **Refusals.** The first line, the reason lines of `engine/contracts/src/pdf/reason-lines.ts`, then `Send instead:` or
  `next: <step>`, the turn line and END, as `engine/contracts/src/results/write.ts` renders every refusal. Advice for
  the person is a reason line, so `next:` names the step alone. The refused call opens in the turn line under its first
  field's anchor.
