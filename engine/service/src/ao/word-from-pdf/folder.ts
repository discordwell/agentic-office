// A Word file's blocks as the body.md lines a new document's save takes, and its looks as the styles.md lines a
// second save takes once the body holds a paragraph of each style. A heading is written by its style's tag, so a number
// it starts with stays its words; an item is a paragraph with a mark of its list (numbering.ts), as the folder has no
// words for a list as a PDF sets it, and words that only look like a typed number carry a guard; a table is its ⟦table⟧ line, its look in the words a new table's line takes, and a row
// line a row, as the folder writes them, and a table not read as a grid a paragraph a row, its cells with a tab
// between. Each line is escaped as the folder's own.
import { faceWords, gutterWord, heightWord, minimalEscapes, renderMarked, widthsWord } from "@agentic-office/contracts/marks";
import { rowText } from "../../folder/docx/diff/line.ts";
import { rowsOf, type Row } from "../../folder/docx/diff/styles.ts";
import { END_LINE, lineForm, readContent } from "../../folder/docx/parse/line.ts";
import { CELL_ROOM, figureColumns } from "../../core/ops/index.ts";
import { inWord } from "./looks.ts";
import { EMPTY, guard, itemMark } from "./numbering.ts";
import { plainText } from "./text.ts";
import { WORD_GUTTER } from "./widths.ts";
import type { Face, PageSetup, StyleLook, TabAt, TableCell, WordBlock } from "./types.ts";

/** What a save reads a new line as, words in braces at its start as a line's anchor, or its new line's sign, too. */
function readLine(line: string): string {
  const { form } = lineForm(line, new Set());
  return JSON.stringify(form?.k === "line" ? readContent(form.content, false) : (form?.k ?? null));
}

/** A new line's content, escaped as little as the folder's reading allows. */
const escaped = (content: string): string => minimalEscapes(content, readLine);

/** A line's own look words in its [ ], or nothing. */
const look = (words: readonly string[]): string => (words.length === 0 ? "" : `[${words.join(" · ")}] `);

/** A row's tab stops from the page's left edge as look words from the margin: "tabs 88 pt, 160 pt right". */
const sectionLine = (goesOn: boolean): string => `⟦section break · ${goesOn ? "continuous" : "next page"}⟧`;
const TABLE_LINE = "⟦table⟧";

const tabs = (stops: readonly TabAt[], left: number): string[] =>
  stops.length === 0
    ? []
    : [`tabs ${stops.map((s) => `${Math.round(s.at - left)} pt${s.right ? " right" : ""}`).join(", ")}`];

/** A cell's words, with a guard where they look like an item's. */
function guardedCell(c: TableCell): TableCell["text"] {
  const sign = guard(plainText(c.text), true);
  return sign === "" ? c.text : [{ t: "text", text: sign, marks: [] }, ...c.text];
}

const ALIGNMENT: Readonly<Record<TableCell["align"], string>> = { left: "left-aligned", centre: "centered", right: "right-aligned" };

/**
 * A table's lines: its ⟦table⟧ line, which says whether it draws rules (dark ones as Word's Table Grid, light ones as
 * a new table's own), its columns' widths, the room between its columns' words where it is not Word's own, its rows'
 * least height, by which its rows of one line stand as high as the PDF's, and whether its first row is its header row;
 * then a line a row, each cell its fill and its alignment where ao would not give it (it sets figures and their head
 * right). A header row the PDF fills with nothing is "shaded none", which a
 * new table's own header shade does not then take.
 */
function tableLines(b: Extract<WordBlock, { k: "table" }>): string[] {
  // Word adds a cell's margins above and below to the least height of its row. ao's own tables have them, Word's Table
  // Grid none.
  const room = b.lines === "dark" ? 0 : (CELL_ROOM.top + CELL_ROOM.bottom) / 20;
  const height = b.height === null || b.height <= room ? null : b.height - room;
  const words = [
    ...(b.lines === "none" ? ["no lines"] : b.lines === "dark" ? ["Table Grid"] : []),
    widthsWord(b.widths),
    ...(b.gutter >= WORD_GUTTER ? [] : [gutterWord(b.gutter)]),
    // In mm: a table's line reads "rows … pt" as a face, a font of that name and size.
    ...(height === null ? [] : [heightWord({ points: height, rule: "atLeast" }, true, "rows")]),
    b.header ? "header row" : "no header row",
  ];
  const bare = b.header && b.rows[0]?.every((c) => c.fill === null) === true;
  // ao sets a column of figures right by itself: a cell says only an alignment ao would not give it.
  const figures = figureColumns(b.rows.map((r) => r.map((c) => plainText(c.text))), true);
  const said = (c: TableCell, j: number): string[] => {
    const own = figures[j] === "right" ? "right" : "left";
    return c.align === own || c.text.length === 0 ? [] : [ALIGNMENT[c.align]];
  };
  const rows = b.rows.map((r, k) => {
    const fills = r.map((c) => c.fill ?? (k === 0 && bare ? "none" : null));
    const heads = r.map((c, j) => [{ id: null, look: said(c, j) }]);
    return rowText(null, r.map((c) => [guardedCell(c)]), undefined, heads, { fills });
  });
  return [`[${words.join(" · ")}] ${TABLE_LINE}`, ...rows];
}

/** A block's body.md line; `left`: the left margin, from which a row's tab stops are set. */
function lineOf(b: Exclude<WordBlock, { k: "table" }>, left: number): string {
  if (b.k === "empty") return EMPTY;
  if (b.k === "section") return `[${setupWords(b.setup)}] ${sectionLine(b.goesOn)}`;
  const page = b.newPage === true ? ["page break before"] : [];
  if (b.k === "row") {
    const cells = b.cells.map((c) => renderMarked([{ t: "text", text: c, marks: [] }], [])).join("⇥");
    return escaped(`${look([...tabs(b.stops, left), ...page])}${guard(b.cells.join(" "))}${cells}`);
  }
  const text = renderMarked(b.text, []);
  const after = b.after === undefined ? [] : [`${b.after} pt after`];
  if (b.k === "title" || b.k === "subtitle")
    return escaped(`${look([b.k === "title" ? "Title" : "Subtitle", ...after, ...page])}${text}`);
  const before = "before" in b && b.before !== undefined ? [`${b.before} pt before`] : [];
  if (b.k === "heading") return escaped(`${look([`Heading ${b.level}`, ...before, ...after, ...page])}${text}`);
  if (b.k === "paragraph") {
    const tight = b.tight && b.after === undefined ? ["0 pt after"] : [];
    const space = [...before, ...after, ...tight];
    const under = b.from === undefined ? [] : [`indent ${Math.max(0, Math.round((b.from - left) * 2) / 2)} pt`];
    return escaped(`${look([...under, ...space, ...page])}${guard(plainText(b.text))}${text}`);
  }
  return `${look(page)}${itemMark(b.list, b.level, b.gap)}${escaped(text)}`;
}

const length = (pt: number, metric: boolean): string =>
  metric && Math.abs(pt / (72 / 25.4) - Math.round(pt / (72 / 25.4))) < 0.05
    ? `${Math.round(pt / (72 / 25.4))} mm`
    : `${pt} pt`;

/** The page set-up as an end line's words: "A4 portrait · margins 20 mm", each side named where they differ. */
export function setupWords(s: PageSetup): string {
  const m = s.mirrored === true ? { ...s.margins, left: s.margins.right, right: s.margins.left } : s.margins;
  const sides = [m.top, m.right, m.bottom, m.left];
  const margins = sides.every((v) => v === m.top)
    ? `margins ${length(m.top, s.metric)}`
    : `margins ${(["top", "right", "bottom", "left"] as const).map((k) => `${length(m[k], s.metric)} ${k}`).join(", ")}`;
  const columns = s.columns === undefined ? "" : ` · ${s.columns} ${s.columns === 1 ? "column" : "columns"}`;
  return `${s.paper} ${s.landscape ? "landscape" : "portrait"} · ${margins}${columns}`;
}

/**
 * body.md as a new document's holds it, `first` its one line, the end line with the page set-up `setup`: a save of its
 * own before the body's, since a save that changes the page fits the tables it makes to the new text width, which the
 * widths a table's line gives then do not hold.
 */
export const pageText = (setup: PageSetup, first: string): string =>
  `${first}\n[${setupWords(setup)}] ${END_LINE}\n`;

/**
 * body.md's lines: the blocks, each section's rows' tab stops from its own left margin, an empty line between two
 * tables, then the end line with the last section's page set-up. `first`, the starter's one anchor, goes on the first
 * line that is no table's, or alone after the last table: a new table goes before or after the starter's paragraph.
 */
export function bodyText(blocks: readonly WordBlock[], setup: PageSetup, first: string): string {
  const ends = blocks.flatMap((b) => (b.k === "section" ? [b.setup] : []));
  let section = 0;
  let anchored = false;
  // A new section takes what its line leaves unsaid from the last one's page set-up.
  const said = blocks.map((b) => (b.k === "section" && setup.columns !== undefined ? { ...b, setup: { columns: 1, ...b.setup } } : b));
  const lines = said.flatMap((b, k) => {
    const left = (ends[section] ?? setup).margins.left;
    if (b.k === "section") section++;
    if (b.k === "table") return [...(blocks[k - 1]?.k === "table" ? [""] : []), ...tableLines(b)];
    const line = anchored ? lineOf(b, left) : `${first} ${lineOf(b, left)}`;
    anchored = true;
    return [line];
  });
  return [...lines, ...(anchored ? [] : [first]), `[${setupWords(setup)}] ${END_LINE}`].join("\n") + "\n";
}

/** A style's line with the look's face, colour, spacing and alignment in place of its own; others kept. */
function restyledRow(row: Row, look: StyleLook): string {
  const f: Face = inWord(look.face);
  // A PDF font with no name keeps the style's own, one for each script where the row names them so.
  const font = f.font === "" ? (row.face?.font ?? null) : f.font;
  const face = `${font === null ? "" : `${font} `}${f.size}${f.bold ? " bold" : ""}${f.italic ? " italic" : ""}`;
  const s = row.spacing;
  const before = look.before ?? s.before;
  const after = look.after ?? s.after;
  const line = look.pitch === undefined || look.pitch === null ? s.line : look.pitch;
  const align = look.centered === true ? "centered" : look.justified === true ? "justified" : null;
  const kept = row.rest === "" ? [] : row.rest.split(" · ");
  const items = [
    ...(font === null ? faceWords(row.fonts) : []),
    face,
    ...(f.color === "000000" ? [] : [`colour ${f.color}`]),
    ...(before === 0 ? [] : [`${before} pt before`]),
    ...(after === 0 ? [] : [`${after} pt after`]),
    `line ${line}`,
    ...(s.keep ? ["keep with next"] : []),
    ...(s.lines === true ? ["keep lines together"] : []),
    ...(s.pageBreak === true ? ["page break before"] : []),
    ...(align === null ? [] : [align]),
    ...kept,
  ];
  const head = row.key.startsWith("[") ? `${row.key}     ` : `${row.key.padEnd(12)}${row.style} · `;
  return `${head}${items.join(" · ")}`;
}

/** styles.md with each style `looks` names given its look; the file's other lines as they were. */
export function stylesText(text: string, looks: ReadonlyMap<string, StyleLook>): string {
  const rows = new Map(rowsOf(text).map((r) => [r.line, r]));
  return text
    .split("\n")
    .map((raw, k) => {
      const row = rows.get(k + 1);
      const look = row === undefined ? undefined : looks.get(row.style);
      return row === undefined || look === undefined ? raw : restyledRow(row, look);
    })
    .join("\n");
}
