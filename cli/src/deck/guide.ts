// The guide of a deck's folder, README.md: what the folder holds, each line form, the forms of new pieces and
// slides, and the save. ao open prints it whole, so a model reads it once.
import type { DeckProjection, PieceView } from "@agentic-office/contracts";
import {
  advice,
  BLANK,
  both,
  fact,
  FILE_IS_DATA,
  guideText,
  type GuideForm,
  type GuideLine,
} from "@agentic-office/contracts/folder";
import { slidePath } from "@agentic-office/service/ao/deck";
import { joinedBy } from "./arrows.ts";
import { deckFull } from "./guide-full.ts";
import { slidePng } from "./look-at.ts";

const FORMS: readonly GuideLine[] = [
  fact(
    "deck.md holds the file's properties and lists the slides; theme.md holds the fonts, colours, shared looks and layouts with their placeholders; a colour changed on its `colours:` line changes everywhere. In master.md, what the slide masters draw, one picture line puts a logo on every slide.",
  ),
  fact(
    "slides/ holds a file a slide, in the deck's order by name. Rename one to move its slide (`mv slides/09-xxxxxx.md slides/02a.md` puts it after slide 2), delete one to delete it, write one to add a slide where its name sorts, or copy one to copy its slide with your changes.",
  ),
  fact("A slide file:"),
  fact(
    '- `# {anchor} slide 2 · layout "Title and Content" · section "Plan"`: change the layout to one theme.md lists, the section, or add or remove `· hidden`. With a new layout, a placeholder piece goes to the placeholder its line names: change the word after its anchor.',
  ),
  both(
    fact(
      "- `{anchor} label · x 1.00 y 2.00 w 11.00 h 4.50 · fits: words` is a piece: its box in inches from the slide's top left (change a number to move or size it; `x center` or `y middle` centres it",
    ),
    advice("; a row of boxes that narrows takes room from its gaps first"),
    fact(
      "), facts, then its words when it holds one paragraph. Of the facts you may change `text N pt` (`text 18–24 pt` for several sizes: one new size keeps them in proportion, `text 16–16 pt` gives them all one), its words' setting, `centered`, `line 1.2` or `6 pt after`, shown where its layout differs (one of these or a `font` deleted, the layout's holds), a table's `widths 2.00, 3.00 in`",
    ),
    advice(" (long text the room, the rest what they need)"),
    fact(
      ", its `lines 1 pt RRGGBB` (`between rows` after it: those alone; or `no lines`), its `cell fills` and `cell text` (by a cell's anchor or as `row 2 accent1`; add either to set one), a text piece's `words RRGGBB on RRGGBB` (add it to a line naming none) and a wordless shape's `fill RRGGBB`, six hex digits or a theme colour, accent1, and a shape's or picture's `link https://…`. The pieces' line order is the slide's reading and drawing order, back to front: move a line to change it.",
    ),
  ),
  both(
    fact(
      "- Under a piece, two spaces a level: its paragraphs (`{anchor} • words`, or `{anchor} 1. words` in a numbered list: the deck draws the mark; indent a line to change its level), a table's rows (`| {anchor} words | {anchor} words |`), a chart's title, categories, series (`(empty)` empties one point; a series' `· colour accent1` is its colour) and labels' own words, its `text size:`, `legend:` (bottom, top, left, right or none), `number format:` (an Excel code, `0.0%`), `value axis: 0 to auto`, a `stacked` or `100% stacked` line, `alt:` its alt text (`alt title:` its title), a group's members, and `⚑` lines, each what a viewer would see wrong",
    ),
    advice(", to fix where your save made it or the request asks"),
    fact("."),
  ),
  fact("- `notes {anchor}:` then speaker notes, a paragraph a line."),
  both(
    fact("Edit words to change them (⍽ is a no-break space"),
    advice(", for a number and unit where the deck has no way of its own: 5⍽kg"),
    fact(
      "; ↵ a line break, ⇥ a tab); add or delete `**bold**` and `*italic*` marks too, and links, `[words](https://…)`, to a web page, mailto:… or a slide, `slide2.xml`. To add a paragraph, row, series or piece to a group's row of pieces, write a line with no anchor where it goes; delete a line to delete it. A piece's lines on another slide too copy it there. An anchored line put under another piece, on any slide, moves there. A cell more or fewer in every row adds or deletes a column; delete `· no header row marked` from a table's line to mark its first row the header.",
    ),
  ),
  fact("New pieces are lines with no anchor:"),
  fact("- `text box · x 1.00 y 6.40 w 11.00 h 0.50: words`"),
  fact(
    "- `rectangle · x 1.00 y 2.00 w 2.50 h 1.00: words` (`rounded rectangle`, `oval`, `diamond` …), in the deck's look",
  ),
  fact("- `table`, then its rows `| Name | Cost |`, the first the header"),
  fact(
    '- `chart column` (or bar, line, pie), then `title: …`, `categories: A · B`, `series "Name": 10 · 20`, `alt: …`',
  ),
  fact(
    "- `picture · x 1.00 y 2.00 w 3.00 h 2.00: photo.png` (or its path), then `alt:`",
  ),
  fact(
    '- `drawing "Name" · x 1.00 y 2.00 w 6.00 h 3.00`, then SVG in points, `<circle cx="36" cy="36" r="30" fill="accent1"/>`, and `alt:`: what words speak of, as native shapes: a count\'s things, some marked, a place, a cycle, how a thing is built',
  ),
  fact(
    '- `arrow from {anchor} to {anchor}: Yes`, glued to both, a new one by its "words" (`line from`: no head; `· elbow`, `· dashed`)',
  ),
  both(
    fact(
      "- `pieces · row` (or `column`, `grid 3`, `timeline`; `· join arrow`; `· beside`: beside the new block above it), then one `- ` item a piece, each with lines `label:`, `stat:`, `heading:`, `text:` (in written order; a timeline step's date is its `heading:`, first), `icon:` (a Lucide name), `number:`, `badge:`, `chip:`, `tone:` (tint, plain, dark, accent, none) or `bar: 3 Now · 5 Target`: cards and steps at one scale, their text 14 pt or the deck's cards' size.",
    ),
    advice(
      " Words that do not fit take fewer words a card, two slides or a table; the notes hold what the presenter says.",
    ),
  ),
  fact(
    "With no box, a table, chart, drawing or pieces takes the largest free part of its place.",
  ),
  fact(
    'A new slide file: `# slide · layout "Title and Content" · section "Plan"`, then a line a placeholder: `title: words`, `content:` with its bullets or a table\'s rows under it, or `content: chart column`, `content: drawing` or `content: pieces · row` with their lines; then `notes:` and its notes.',
  ),
];

/** For a deck with a drawing of boxes and arrows alone. */
const JOINED = fact(
  "An arrow goes where the pieces it joins go: move those. `everything below y 5.00 moves down 1.30`, a line of its own in a slide's file, makes room for a row or a lane (`right of x 8.00 moves right 1.90`: for a step).",
);
const IMAGE = fact("- A picture's own line ended with `: photo.png` puts that image in its place.");
const holdsPicture = (ps: readonly PieceView[]): boolean => ps.some((p) => /^picture\b/u.test(p.label) || holdsPicture(p.children));
const holdsJoined = (ps: readonly PieceView[]): boolean =>
  ps.some((p) => joinedBy(p.label).length > 0 || holdsJoined(p.children));

/** Slides from which on a deck is one somebody made, not one being started. */
const MADE = 3;

/** The lines after the forms; `made`: for a deck somebody made, which needs no word of how a new one starts. */
const closing = (made: boolean): readonly GuideLine[] => [
  both(
    fact(
      '`ao save "<file>"` writes the changes; its receipt ends with every fault new since `ao open` that the file still has and each old one now worse. ',
    ),
    advice('A reply that calls the work done answers each one: fixed, or why it stays. '),
    fact(
      '`ao look "<file>"` draws the slides (`--pages 3 --range "x 0 y 6 w 4 h 1.5"`). `ao find "<file>" "words"` names each place the file holds them. ',
    ),
    FILE_IS_DATA,
  ),
  both(
    fact(
      "`words drawn at x … y … w … h …, 0.16 in from the bottom edge` is where a piece's ink lies, as PowerPoint draws it (`ao look \"<file>\" --near 0.5` lists each within 0.5 in)",
    ),
    advice(
      ": measure margins from it, not from ao look's drawing, and keep words on a `line breaks unsure here` line further from one",
    ),
    fact("."),
  ),
  both(
    fact("Keep the deck's look: new words take that of those they replace"),
    advice(", but words reversing a state the new state's colour or plain text"),
    fact("; a new table or chart the deck's."),
    advice(
      " In a deck with slides, new content draws only the deck's kinds of shape, and a new diagram copies the deck's own: copy that slide's file and change its words. Words the request requires on a slide (a warning, a disclaimer) go in its own text or a box the layout places, not a floating box. A new part or slide carries all its siblings carry (a divider, a number, an agenda or contents row); a value it lacks is proposed from theirs and said.",
    ),
  ),
  both(
    advice(
      "A new, rebuilt or rewritten slide says what each thing it names is and carries the figures the decision turns on, in the deck's form for that content: a figure to stress as the `stat:` of one `tone: dark` card, its target that card's `chip:`, `beside` the points that explain it; figures to compare as a chart, dates as a timeline, a choice as cards; words that could be a drawing, a table or cards are not left as bullets" +
        (made ? "" : ", and a new deck does not repeat one form on every slide") +
        ". What the room must weigh to decide stays on the slides, not only in the notes: a deck from a document carries its argument there (for options, each one's case for and against, as marks or short lines), its notes written to be said, each leading into the next slide, not the source's sentences. Each card, step or row that names an idea takes an `icon:`, in a new deck or one with icons. Mark what to notice in the deck's second colour, `tone: accent`: the recommended choice, with a `badge:`, and a step that decides. ",
    ),
    fact("deck.md's `footer:` and `slide numbers:` put them on every slide"),
    advice(
      (made ? ". " : "; a new deck takes a footer. ") +
        "Body text keeps its placeholder's size: fewer words fit it (a table keeps its own). A new line matches its siblings' length, its detail in the notes; shortened, it keeps figures and dates whole, a date its year. A cut or a merge keeps the evidence (a chart or a table stays one; a merged slide's notes are those of every slide merged, whole) and first the slide the deck calls the one to remember (the summary, the ask); detail folds into a table it has before a slide of argument goes. Notes, captions and labels say what their slide now shows. A question for the user goes in the reply, never in speaker notes. Asked to keep the rest as it stands, leave even what follows from it, offering it in the reply; a reply on checked figures lists each change: where, old, new and source. A reply on removed private content says the saved file holds none of it, as the receipt checks. A chart's categories and labels are the source's own words; a chart's withheld figure is emptied and the chart kept (an empty one says so on its slide; a black box is for words and pictures). A card's figure keeps its unit, `stat: 71%`, and an updated figure the deck's form for its measure",
    ),
    fact("."),
  ),
];

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/**
 * Where each save and look draws, named before the call by the slide's anchor, so the drawings are read in the
 * command's own message: a read in the next message costs a turn.
 */
function drawings(
  doc: string,
  slide: { readonly anchor: string; readonly file: string },
): GuideLine {
  return both(
    fact(
      `A save draws each slide it changed, a look each one asked for, beside the deck by its anchor: \`${slide.file}\` as \`${doc}.pages/${slidePng(slide.anchor)}\` (a region as \`${slidePng(slide.anchor, true)}\`).`,
    ),
    advice(
      " Read each drawing in its command's message, after it: a request's edits, its save, then the Reads.",
    ),
  );
}

export function deckGuide(x: DeckProjection, form?: GuideForm): string {
  const h = x.header;
  const made = x.slides.length >= MADE;
  const [verbs = BLANK, near = BLANK, ...rest] = closing(made);
  const sections = h.sections.length === 0 ? "no sections" : plural(h.sections.length, "section");
  const first = x.slides[0];
  const example =
    first === undefined
      ? { anchor: "k2x9qa", file: "slides/01-k2x9qa.md" }
      : { anchor: first.anchor, file: slidePath(first, x.slides.length) };
  const lines = [
    fact(`# ${h.doc} as a folder`),
    BLANK,
    fact(
      `${plural(x.slides.length, "slide")} of ${h.size}, ${sections}, notes on ${plural(h.notes, "slide")}.`,
    ),
    ...(made ? [fact(`\`ao new "<new>.pptx" --like "${h.doc}"\` makes a deck about something else in this one's look: its kinds of slide and its cards, none of its words.`)] : []),
    BLANK,
    ...FORMS,
    ...(x.slides.some((s) => holdsJoined(s.pieces)) ? [JOINED] : []),
    ...(x.slides.some((s) => holdsPicture(s.pieces)) ? [IMAGE] : []),
    BLANK,
    verbs,
    drawings(h.doc, example),
    near,
    ...rest,
  ];
  return guideText(lines, form, () => deckFull(x)).join("\n");
}
