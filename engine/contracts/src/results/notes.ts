// The text of each receipt note, for a write's result and a finish's: one line, "note: " and what it says.
import type { ReceiptNote } from "../receipt-notes.ts";
import type { ParaFacts } from "../para-facts.ts";
import { plural, staysSaid } from "../view/lines.ts";
import { andList } from "../pdf-view/words.ts";
import { languagesText } from "./languages.ts";
import { placeText } from "./text.ts";

/** "Calc!B7:F7 (the claim of Calc!A7:F7 gave no value for them)": cells an accepted claim did not check. */
export const uncheckedText = (n: Extract<ReceiptNote, { note: "claim_cells_unchecked" }>): string =>
  `not checked: ${n.cells} (the claim of ${n.anchor} gave no value for them)`;

/** "the page numbers of 2 entries were not checked: 2 headings inside a content control...": update_toc's. */
export function pagesUncheckedText(n: Extract<ReceiptNote, { note: "pages_unchecked" }>): string {
  const s = (k: number): string => (k === 1 ? "s" : "");
  const why = [
    ...(n.held === 0
      ? []
      : [
          `${plural(n.held, "heading")} inside a content control take${s(n.held)} the control's first page`,
        ]),
    ...(n.unnumbered === 0
      ? []
      : [
          `${plural(n.unnumbered, "heading")} lie${s(n.unnumbered)} on no page drawn or in a section whose page numbers carry a chapter number or a format not written`,
        ]),
  ];
  return `the page numbers of ${plural(n.held + n.unnumbered, "entry", "entries")} were not checked: ${why.join("; ")}`;
}

/** "widened with the text, 481.9 pt → 498.6 pt, each column keeping its share": a table a page change took along. */
export function refitText(n: Extract<ReceiptNote, { note: "table_refit" }>): string {
  const pt = (x: number): string => `${Math.round(x * 10) / 10} pt`;
  return `${n.now > n.was ? "widened" : "narrowed"} with the text, ${pt(n.was)} → ${pt(n.now)}, each column keeping its share`;
}

type TableLook = Extract<ReceiptNote, { note: "table_look" }>;

const NO_HEAD: { readonly [why in NonNullable<TableLook["noHead"]>]: string } = {
  blanks: "its rows are labels with blanks to fill in",
  empty: "its first row holds no words",
  unlined: "its line says no lines",
};

/**
 * What the note says of a new table's first row: as its line asked; a header row of labels; a row like the others, as
 * in the table it copies; or none, in a table that lays out the document's lines.
 */
function headerText(n: TableLook): string {
  // A header row its line asked for, or asked off, is as the line says, and so are widths.
  const asked = n.taken?.some((w) => w === "header row" || w === "no header row") === true;
  const sized = n.taken?.some((w) => w.startsWith("widths ")) === true;
  if (n.header === undefined) return "";
  if (asked) return `; its first row is ${n.header ? "a header row, repeated on each page" : "a row like the others"}`;
  if (n.noHead !== undefined)
    return `; it has no header row, as ${NO_HEAD[n.noHead]} ([header row] on its line makes its first row one)`;
  if (n.header)
    return "; its first row, of plain words as labels are, is a header row, repeated on each page ([no header row] on its line takes it off)";
  if (n.like !== null)
    return "; its first row is a row like the others, as that table's first row is ([header row] on its line makes it a header row, repeated on each page)";
  return `; it lays out lines of the document, as its rows hold moved lines or its cells headings, styled lines, or blocks of paragraphs or list items side by side, so it has no lines and no header row${sized ? "" : ", its columns equal"} (on its line, [Table Grid · header row] makes it a ruled table with a header row)`;
}

/** Whose look a new table has, ahead of what it is: a table's of the document, or those of the file it was made like. */
function whoseText(n: TableLook): string {
  if (n.whose === "table") return `has the look of table {${n.like}}: `;
  if (n.whose === "file")
    return "has the look of the tables of the file this one was made like: ";
  return "has ";
}

/** The style a table has, by name, one the document gives every table that names none said as that. */
const styleText = (n: { readonly style: string; readonly byDefault?: true }): string =>
  n.byDefault === true
    ? `the document's default table style, "${n.style}",`
    : `table style "${n.style}"`;

/** "the new table after {x} has the look of table {y}: table style "Table Grid" and...; its cells are "Normal", Arial, 10 pt". */
function tableLookText(n: TableLook): string {
  const face = n.face === null ? "" : `, ${n.face}`;
  const like = n.like === null || n.whose !== undefined ? "" : `, as in table {${n.like}}`;
  const over =
    n.over === undefined
      ? ""
      : `; its columns' longest words need ${n.over} pt more than the text width, so its widest columns break them`;
  const header = headerText(n);
  const taken =
    n.taken === undefined ? "" : `; it took from its ⟦table⟧ line: ${n.taken.join(" · ")}`;
  const shade = n.shade === undefined ? "" : `; its header row is shaded ${n.shade}`;
  const right =
    n.right === undefined
      ? ""
      : `; its figures are right-aligned, in column${n.right.length === 1 ? "" : "s"} ${andList(n.right.map(String))}`;
  return `the new table ${n.where} {${n.anchor}} ${whoseText(n)}${styleText(n)} and ${n.borders}; its cells are "${n.cells}"${face}, ${n.points} pt${like}${header}${shade}${right}${over}${taken}`;
}

const fields = (p: ParaFacts): readonly (readonly [string, string])[] => [
  ["space before", `${p.spaceBefore} pt`],
  ["space after", `${p.spaceAfter} pt`],
  ["line spacing", p.lineSpacing],
  ["keep with next", p.keepWithNext ? "on" : "off"],
  ["alignment", p.align],
  ["border", p.border ?? "none"],
  ["shading", p.shade ?? "none"],
  ["page break before", p.pageBreak === true ? "on" : "off"],
  ["keep lines together", p.keepLines === true ? "on" : "off"],
];

/** The look a new block took from its style's paragraphs, after its style. */
const usualText = (look: readonly string[] | undefined): string =>
  look === undefined || look.length === 0
    ? ""
    : `, with the look most of its paragraphs have: ${look.join(" · ")}`;

/**
 * A thread moved off deleted words, to start or, with none kept before them, end at kept words; `where` names its
 * line. A new comment on deleted words names its quote and the kept word its range takes in. Either says that it
 * stays on those words once the deletion is accepted, where it does.
 */
export const threadMovedText = (
  n: Extract<ReceiptNote, { note: "thread_moved" }>,
  where = `{${n.anchor}}`,
): string => {
  const stays = n.stays === true ? `; ${staysSaid(n.words)}` : "";
  return n.quote === undefined
    ? `note: the thread in ${where} was on deleted words only, which Word does not show, so it now ${n.ends === true ? "ends" : "starts"} at the kept words "${n.words}"${stays}`
    : `note: ${where}: the comment on "${n.quote}" also takes in the kept word "${n.words}", as Word shows no comment on deleted words alone${stays}`;
};

const refLedText = (n: Extract<ReceiptNote, { note: "ref_led" }>): string =>
  `the reference in {${n.anchor}} that read "${n.was}" reads "${n.shown}" now${n.to === null ? "" : ` and leads to {${n.to}} "${n.words}"`}`;

const TAKEN = {
  accept: ["the deletion", "accepting a deletion removes its comments"],
  reject: ["the insertion", "rejecting an insertion removes its comments"],
  delete: ["the words", "deleting words removes their comments"],
} as const;

/**
 * A thread that went with its mark, as Word deletes a comment with it; `where` names the line that listed it. The
 * advice is what the agent can do once the save is written.
 */
export const commentTakenText = (
  n: Extract<ReceiptNote, { note: "comment_taken" }>,
  where = `{${n.anchor}}`,
): string => {
  const [what, rule] = TAKEN[n.by];
  return `note: ${where}: the comment "${n.words}" went with ${what} it sat on: ${rule}, as Word does. To keep its point, add it again on kept words, or say it in your reply`;
};

/** "space after 0 pt → 8 pt, keep with next off → on": the facts that differ. */
export function paraChanges(before: ParaFacts, after: ParaFacts): string {
  const now = fields(after);
  return fields(before)
    .flatMap(([words, was], k) => {
      const is = now[k]?.[1];
      return is === undefined || is === was ? [] : [`${words} ${was} → ${is}`];
    })
    .join(", ");
}

type LookNote = Extract<
  ReceiptNote,
  { note: "table_look" | "table_styled" | "style_changed" | "spacers_removed" | "style_first_use" }
>;
const LOOKS: ReadonlySet<ReceiptNote["note"]> = new Set([
  "table_look",
  "table_styled",
  "style_changed",
  "spacers_removed",
  "style_first_use",
]);

const ALIGNED = {
  left: "left-aligned",
  center: "centred",
  right: "right-aligned",
  justify: "justified",
};

/** A style's first use, with `how` its look is set where the reader edits: what it was where the file defined it. */
export function firstUseText(
  n: Extract<ReceiptNote, { note: "style_first_use" }>,
  how: string,
): string {
  const defined =
    n.defined === undefined
      ? ""
      : n.defined === n.draws
        ? ", as the file defines it"
        : `, in place of the file's ${n.defined}`;
  const others = (n.others ?? []).map((o) => `; {${o.anchor}} was ${o.was}`).join("");
  const apart = n.apart === true ? ", bold so that it stands apart from the body" : "";
  const align = n.align === undefined ? "" : `, ${ALIGNED[n.align]}`;
  const was = n.was === undefined ? "" : `; {${n.anchor}} was ${n.was}${align}`;
  return `note: ${n.style} is new to this document: ${n.draws}${apart}${defined}${was}${others}; ${how}`;
}
const isLook = (n: ReceiptNote): n is LookNote => LOOKS.has(n.note);

/** A note on the look a write gave: a new table's, a table's, a style's, or the space spacers gave. */
function lookText(n: LookNote): string {
  switch (n.note) {
    case "table_look":
      return `note: ${tableLookText(n)}`;
    case "table_styled": {
      const rows =
        n.rows === undefined
          ? ""
          : `; ${plural(n.rows.count, "row")} ${n.rows.whole ? "kept whole on a page" : "free to break across pages"}`;
      const header =
        n.header === undefined
          ? ""
          : n.header
            ? "; its first row repeats at the top of each page"
            : "; its first row no longer repeats";
      return `note: table {${n.anchor}} now has ${styleText(n)} and ${n.borders}${rows}${header}`;
    }
    case "style_changed": {
      const changes = [
        ...(n.face === undefined ? [] : [`face ${n.face.before} → ${n.face.after}`]),
        ...(paraChanges(n.before, n.after) === "" ? [] : [paraChanges(n.before, n.after)]),
      ].join(", ");
      const own =
        n.own === undefined || n.own === 0
          ? "except where one sets its own"
          : `except the ${plural(n.own, "paragraph")} that set a font or size of their own, which keep it (doc.format "run" with \`clear\` takes it off)`;
      const body = `${plural(n.paragraphs, "paragraph")} in the body`;
      const some = n.paragraphs > 0 ? `${n.margins}` : plural(n.margins ?? 0, "paragraph");
      const margins = n.margins === undefined ? [] : [`${some} in the headers and footers`];
      const where = [...(n.paragraphs > 0 || n.margins === undefined ? [body] : []), ...margins];
      const follow = n.paragraphs + (n.margins ?? 0) === 1 ? "follows" : "follow";
      return `note: style "${n.style}": ${changes}; its ${where.join(" and ")} ${follow}, ${own}. Word has no tracked form for a style, so this was written directly`;
    }
    case "style_first_use":
      return firstUseText(
        n,
        `to give it another look, doc.format {"action": "paragraph", "anchor": "${n.anchor}", "toStyle": true} with font, size, color (six hex digits), bold, italic or align, which every paragraph of it takes`,
      );
    case "spacers_removed":
      return `note: ${plural(n.count, "empty paragraph")} that spaced the text went, and the space they gave with them; to keep it, set the space in the style: doc.format {"action": "paragraph", "anchor": "${n.anchor}", "toStyle": true, "spaceAfter": 8}`;
  }
}

function repairedText(n: Extract<ReceiptNote, { note: "input_repaired" }>): string {
  if (n.rule === "note_dropped")
    return `note: text was dropped, as outcome "${n.to}" takes none; say it to the user in your reply`;
  const to = n.rule === "one_document" ? "was dropped" : `was read as "${n.to}"`;
  return `note: ${n.field} was repaired (${n.rule.replaceAll("_", " ")}): "${n.from}" ${to}`;
}

function olderBaseText(n: Extract<ReceiptNote, { note: "older_base_accepted" }>): string {
  const since =
    n.turnStart === undefined
      ? `your base ${n.given} is older than draft ${n.current}`
      : `your base ${n.given} is from an earlier turn, and this turn started at draft ${n.turnStart}`;
  const then = n.turnStart === undefined ? "since" : "since then";
  return n.own === true
    ? `note: ${since}; only your own writes changed the blocks you targeted ${then}, and what you quoted still holds, so it was accepted`
    : `note: ${since}; the blocks you targeted had not changed ${then}, so it was accepted`;
}

/** A change of page numbering a tracked save wrote directly, with `how` it is taken back where the reader edits. */
export const numberingDirectText = (how: string): string =>
  `note: Word cannot show or reject a change of page numbering, so it was written directly, not tracked: to take it back, ${how}`;

export function noteText(n: ReceiptNote): string {
  if (isLook(n)) return lookText(n);
  switch (n.note) {
    case "input_repaired":
      return repairedText(n);
    case "older_base_accepted":
      return olderBaseText(n);
    case "folded":
      return `note: ${plural(n.count, "look-alike character")} matched after folding (${n.kinds.join(", ")}); the document's own characters were kept`;
    case "style_inherited":
      return `note: the new block took style "${n.style}" from {${n.from}}${usualText(n.look)}`;
    case "next_style":
      return `note: the new block took style "${n.style}", which Word gives a paragraph made after {${n.from}}${usualText(n.look)}`;
    case "definition_added":
      if (n.own === true)
        return `note: the new list is ${n.name === "Bullets" ? "bulleted" : "numbered"} as the document's own list${n.direct === true ? "" : "; its definition was added directly: Word has no tracked form for it, and rejecting the change leaves it unused"}`;
      return `note: the ${n.what} definition "${n.name}" was added directly: Word has no tracked form for it, and rejecting the change leaves it unused`;
    case "numbering_direct":
      return numberingDirectText(`set pageNumbersFrom to ${n.was ?? "null"}`);
    case "found_by_text":
      return `note: "${n.expect}" was found once, in {${n.anchor}} (${placeText(n.place)})`;
    case "atoms_unformatted":
      return `note: in {${n.anchor}} ${n.atoms.join(", ")} kept the formatting they had`;
    case "fields_left":
      return `note: the numbers changed: cross-references to them now show the new ones; the old stay in ${n.fields.join(" and ")} until Word updates its fields`;
    case "ref_led":
      return `note: ${refLedText(n)}`;
    case "notes_renumbered":
      return `note: notes renumbered: ${n.notes.map((x) => `⟦${x.kind} ${x.was}⟧ is now ⟦${x.kind} ${x.now}⟧`).join(", ")}`;
    case "item_renumbered":
      return `note: the next item {${n.anchor}} now reads "${n.label}"`;
    case "paragraph_emptied":
      return `note: {${n.anchor}} was emptied, not deleted: its text was deleted and its paragraph stays, because a cell, note, header, footer or body always holds one paragraph`;
    case "claim_cells_unchecked":
      return `note: ${uncheckedText(n)}`;
    case "pages_unchecked":
      return `note: ${pagesUncheckedText(n)}`;
    case "thread_moved":
      return threadMovedText(n);
    case "comment_taken":
      return commentTakenText(n);
    case "table_refit":
      return `note: table {${n.anchor}} ${refitText(n)}, as its section's text width changed`;
    case "languages_marked":
      return languagesText(n);
  }
}
