# Deck goldens

Written by hand, as the texts the deck code must reproduce.

| File                                                              | What it is                                                                                     | Checked by                     |
| ----------------------------------------------------------------- | ---------------------------------------------------------------------------------------------- | ------------------------------ |
| `golden-deck.ts`, `golden-deck-slides.ts`, `golden-deck-parts.ts` | One fixed `DeckProjection` of the FY27 briefing fixture at draft 0                             | `src/deck/golden.test.ts`      |
| `pa.txt`, `plain.txt`                                             | That value as P-A and as the plain control, through the MCP `CallRenderer` over the deck tools | `src/deck-view/golden.test.ts` |
| `ask-1.txt`, `ask-3.txt`                                          | The receipts of asks 1 and 3; 3 runs after 1, in one turn                                      | `src/deck/golden.test.ts`      |
| `ask-7.txt`, `ask-9.txt`, `ask-18.txt`                            | The receipts of asks 7, 9 and 18, each from draft 0 of a fresh session                         | `src/deck/golden.test.ts`      |
| `card.txt`                                                        | The card under the reply after asks 1 and 3                                                    | `src/deck/golden.test.ts`      |

`src/deck-view/golden.test.ts` renders the projection and compares P-A and the plain control byte for byte. The
receipts and the card are checked for their shape only.

The fixture deck is `engine/testing/src/fixtures/fy27-briefing.pptx`. Ask 1 is one `doc_edit` of slide 3's title; ask
3 one `doc_edit` with three edits; ask 7 one `deck_bullets` move of `{2wn9cs}` before `{4n0md3}`; ask 9 one
`deck_slides` duplicate of `{8t0cqf}` with `replace` FY27 to FY28; ask 18 one `deck_style` match on `{8t0cqf}`.

## Anchors

The anchors are minted as the service mints them: `drawAnchor` from a seeded entropy (seed 27), in document order:
each slide in presentation order; its anchor; then each piece in spTree order, followed by its bullet group (when its
body holds two units), its paragraphs, its cells row by row, and its members depth first; then the slide's notes and
their paragraphs. A piece or a cell of one paragraph stands for it and mints none. The copy of ask 9 mints with
`mintForOp("proposal-1", 1, index)`, the same order.

## Rules the texts follow where examples differ

A golden follows one rule everywhere.

- A piece line prints its flags before its words: slide 4's title shows its `⚑` before "Costs by fund".
- The plain control is the whole deck in the plain view, not one slide, so its END line is P-A's. It counts only the
  `⚑` it prints: departures are not shown, so 3 on slides 4 and 5, 1 and 2 on their slide lines.
- The plain view prints a flag's words up to its first comma: "⚑ wholly off the slide", "⚑ in front of chart {s1h53c}".
- A box of bullets counts its level-1 bullets and its sub-points apart, in every text: ask 7's box is "6 bullets, 1
  sub-point", not "7 bullets", and its moved sub-point prints whole.
- `turn so far` counts live operations, as `TurnLedger.landed` does: ask 3, after ask 1, is "4 changes landed".
- Ask 1's proven-unchanged line counts the fixture's own parts: 52 in all, 51 unchanged (slide 3's relationships
  among them), 33 in the four surfaces it names, 18 other.
- Ask 9's source has no notes slide, so the copy carries nothing more; ask 18 removes 2 run properties (a size and a
  face), not attributes.
- The card lists what is never checked in full: PowerPoint's repair, how charts and animations play, and each
  substitute face.
- The fits are set by hand, not measured from the fixture's fonts.

## The render rules the texts follow

- Header: the deck line, the data notice, the theme line, `colours:` with the ten slots a person picks from, `layouts
  used:`, `sections:`, in P-A only `classes:`, then `kept as is:`, `hidden:` (with "notes on N slides" counted from the
  slides' notes), `flagged:`, `slides:` and one line per slide.
- `classes:`: classes with one source share a line, `id: label` joined by `·`, then the source, then the reach: one
  class's alone ("4 slides"), several as `id reach` joined by `, `; an empty reach prints nothing. Lines after the
  first are indented 9 spaces.
- A piece line: anchor; its placeholder name, else its label; its label when that differs from the placeholder name;
  its class where the value sets one; its unit summary ("3 bullets, 1 sub-point", "table 4 × 4"); its box; its fit (a
  piece with bullets prints its free space); its flags; its facts; `alt`; `kept as is:`; then a one-paragraph piece's
  words. Members, bullets and rows are indented two more spaces; a sub-point two more again.
- A fit is "fits", "fits, approximate", or a `⚑ overflows by X in (needs Y in)`; an approximate fit never overflows.
- Plain: each slide's `SLIDE n of N` line, its text in tree order (a title as `# `, each paragraph and cell with its
  anchor, sub-points indented), then its shapes flat in tree order, each with its element, `p:cNvPr` id and name,
  placeholder type and a non-zero idx, box, fit, flags, and a body's paragraph count or a one-paragraph piece's words.
