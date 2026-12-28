// A deck's folder laid out in memory, as the calls show it: each line of a slide's file with its name, the slide and the
// shape it is on, and the text a caller reads and writes, which has no anchor in it.
import type { OpenDocument } from "@agentic-office/contracts";
import { breaksOf, matchText } from "@agentic-office/contracts/marks";
import type { FiledSlide } from "@agentic-office/deck/as-filed";
import type { FiledLayout } from "@agentic-office/deck/laid-out";
import { deckThreads, type DeckThread } from "@agentic-office/service/core/deck-comments";
import { diagramPoints } from "@agentic-office/service/core/deck-diagrams";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import { cellText, chartFigures, oneLine, plainOf, slideLines, type FolderPiece } from "@agentic-office/service/ao/deck";
import type { Box } from "../types.ts";
import { plain } from "./reworded.ts";
import type { DeckChart, DeckComment, DeckLine } from "./types.ts";

export interface Laid extends DeckLine {
  /** The folder's file it stands in, and its place there, from 0. */
  readonly file: string;
  readonly at: number;
  /** How far in its box's lines stand there, and what names it there, `{e47mb8} `, behind the spaces its own text starts with. */
  readonly pad: string;
  readonly brace: string;
  /** The bullet or number a paragraph's text starts with, with the spaces round it; "" for none. */
  readonly mark: string;
  /** The words of a SmartArt diagram's shape, which stand on no line of the folder: its id in the diagram. */
  readonly point?: string;
}

const EMU_IN_POINT = 12_700;
const points = (b: NonNullable<FolderPiece["box"]>): Box => [b.x / EMU_IN_POINT, b.y / EMU_IN_POINT, b.w / EMU_IN_POINT, b.h / EMU_IN_POINT];
const indentOf = (s: string): number => s.length - s.trimStart().length;

/** Words as they are read, without the marks a line shows them with; a line break within them is a `\v`. */
export const wordsRead = (text: string): string => plainOf(matchText(breaksOf(oneLine(text)))).replaceAll("\n", "\v");

/** What the lines of a deck's slides are read from beside each slide. */
export interface LinesFrom {
  readonly doc: OpenDocument;
  /** The comments on each slide, by its id in the file. */
  readonly threads: ReadonlyMap<number, readonly DeckThread[]>;
}
export function linesFrom(doc: OpenDocument, deck: DeckModel): LinesFrom {
  const ids = new Set<string>();
  const slides = new Set(deck.slides.map((s) => s.key));
  // A comment under an id that another has already is not told twice.
  const all = deckThreads(doc, deck).filter((c) => slides.has(c.slide) && !ids.has(c.id) && ids.add(c.id));
  return { doc, threads: Map.groupBy(all, (c) => c.slide) };
}

function chartOf(doc: OpenDocument, pieces: FiledSlide["pieces"], p: FolderPiece): DeckChart | null {
  const model = pieces.get(p.anchor);
  const c = p.chart;
  if (c === null || model === undefined) return null;
  const { fixed, ...figures } = chartFigures(doc, model);
  return { type: c.type, title: c.title, ...figures, readOnly: fixed };
}

/** The word a chart's or an alt text's line begins with, which names it under its box: `title`, `series "Boats"`. */
const keyOf = (text: string): string => /^((?:series|label) "(?:[^"\\]|\\.|"(?!:))*"(?: \d+)?|[^:"]+?)(?::|$)/su.exec(text)?.[1] ?? text;

/** A line of the folder that stands for `l` with this text. */
export const asLine = (l: Pick<Laid, "pad" | "brace">, text: string): string => {
  const own = text.trimStart();
  return `${l.pad}${" ".repeat(text.length - own.length)}${l.brace}${own}`;
};

/** The place of the cell whose words show at row r, column c of a table: that cell's own, or the one it is joined to. */
function shownAt(table: PieceModel["table"], r: number, c: number): readonly [number, number] {
  while (r > 0 && table?.rows[r]?.cells[c]?.vMerge === true) r--;
  while (c > 0 && table?.rows[r]?.cells[c]?.hMerge === true) c--;
  return [r, c];
}

/** The words in a diagram's shapes as lines under its box. */
function pointLines(doc: OpenDocument, model: PieceModel | undefined, box: Laid): Laid[] {
  if (model?.kind !== "smartart") return [];
  const had = new Set<string>();
  return diagramPoints(doc, model).map(({ id, level, text }): Laid => {
    const short = id.replace(/[^0-9a-z]/giu, "").slice(0, 8).toLowerCase();
    const line = `${box.line}:${had.has(short) ? id : short}`;
    had.add(short);
    const mark = " ".repeat(2 * (level - 1));
    const words = text.replaceAll("↵", "\v");
    return { ...box, line, kind: "paragraph", under: box.line, box: null, text: `${mark}${words.split("\n").map(plain).join(" ¶ ")}`, words, bullet: null, mark, file: "", at: -1, pad: "", brace: "", point: id };
  });
}

/** A slide's lines with the comments that are on each: on its shape's own line, else on the slide's. */
function withComments(lines: Laid[], threads: readonly DeckThread[]): Laid[] {
  const out = new Map<string, DeckComment[]>();
  // Of two shapes with one id the first is meant, as the edits take it.
  const boxes = new Map(lines.toReversed().flatMap((l) => (l.kind === "box" ? [[l.shape, l.line] as const] : [])));
  for (const c of threads) {
    const line = c.shapes.toReversed().flatMap((id) => boxes.get(id) ?? [])[0] ?? lines[0]?.line ?? "";
    const { id, author, date, text, settled } = c;
    const answers = c.answers.map((a) => ({ id: a.id, author: a.author, date: a.date, text: a.text }));
    out.set(line, [...(out.get(line) ?? []), { id, author, date, text, settled, answers }]);
  }
  return lines.map((l) => (out.has(l.line) ? { ...l, comments: out.get(l.line) ?? [] } : l));
}

/** Every line of one slide's file, in their order. `slideId`: the slide's id in the deck's file; `file`: the folder's own. */
export function linesOfSlide({ doc, threads }: LinesFrom, { slide: s, pieces }: Pick<FiledSlide, "slide" | "pieces">, slideId: number, file: string): Laid[] {
  const under = new Map<FolderPiece, FolderPiece>();
  const holds = (p: FolderPiece): void => p.children.forEach((c) => (under.set(c, p), holds(c)));
  s.pieces.forEach(holds);
  const indents = new Map<FolderPiece | null, number>([[null, 0]]);
  const names = new Map<string, number>();
  const own = { slide: s.number, slideId, file };
  const none = { shape: null, under: null, box: null, words: null, bullet: null, mark: "", pad: "", brace: "" };
  const lines = slideLines(s).flatMap(({ text: raw, of, piece, paragraph, row }, at): Laid[] => {
    const line = { ...own, ...none, at };
    if (of === "flag") return [];
    if (of === "head") return [{ ...line, line: s.anchor, part: "slide", kind: "slide", text: raw.replace(/^# \{[a-z0-9]+\} slide \d+/u, "# slide") }];
    if (of === "notes") return [{ ...line, line: s.notes.anchor, part: "notes", kind: "notes", text: "notes:", words: s.notes.paragraphs.map((p) => wordsRead(p.text)).join("\n") }];
    if (paragraph !== undefined) {
      const pad = " ".repeat(piece === null ? 2 : (indents.get(piece) ?? 0) + 2);
      const brace = paragraph.anchor === null ? "" : `{${paragraph.anchor}} `;
      const level = " ".repeat(2 * (paragraph.level - 1));
      const mark = paragraph.bullet === null ? level : `${level}${paragraph.bullet} `;
      return [{ ...line, line: paragraph.anchor ?? "", part: piece === null ? "notes" : "slide", kind: "paragraph", shape: piece?.file.id ?? null, under: piece?.anchor ?? s.notes.anchor, text: `${mark}${oneLine(paragraph.text)}`, words: wordsRead(paragraph.text), bullet: paragraph.bullet, mark, pad, brace }];
    }
    if (piece === null) return [];
    const on = { ...line, part: "slide" as const, shape: piece.file.id };
    if (of === "piece") {
      const [pad, brace] = [" ".repeat(indentOf(raw)), `{${piece.anchor}} `];
      indents.set(piece, pad.length);
      const chart = chartOf(doc, pieces, piece);
      const paras = piece.units.flatMap((u) => u.paragraphs);
      const isWorded = paras.length > 0 || (piece.placeholder !== null && piece.file.element === "sp");
      const box: Laid = {
        ...on,
        line: piece.anchor,
        kind: "box",
        under: under.get(piece)?.anchor ?? null,
        box: piece.box === null ? null : points(piece.box),
        // Its words stand under it, and can be changed.
        text: raw.slice(pad.length + brace.length).replace("kept as is, text not editable here", "kept as is"),
        words: isWorded ? paras.map((p) => wordsRead(p.text)).join("\n") : null,
        pad,
        brace,
        ...(chart === null ? {} : { chart }),
      };
      return [box, ...pointLines(doc, pieces.get(piece.anchor), box)];
    }
    const pad = " ".repeat((indents.get(piece) ?? 0) + 2);
    if (row !== undefined) {
      const rows = piece.table ?? [];
      const r = rows.indexOf(row);
      const cells = row.map((c, k) => {
        const [r0, k0] = shownAt(pieces.get(piece.anchor)?.table ?? null, r, k);
        const to = rows[r0]?.[k0]?.anchor;
        return { cell: c.anchor, text: cellText(c.text), ...(to === undefined || to === c.anchor ? {} : { joinedTo: to }) };
      });
      return [{ ...on, line: `${cells[0]?.cell ?? ""}:row`, kind: "row", under: piece.anchor, text: `| ${cells.map((c) => c.text).join(" | ")} |`, cells, pad }];
    }
    const text = raw.slice(pad.length);
    // Two series of one name are told apart by their place.
    const key = `${piece.anchor}:${keyOf(text)}`;
    const nth = (names.get(key) ?? 0) + 1;
    names.set(key, nth);
    return [{ ...on, line: nth === 1 ? key : `${key} ${nth}`, kind: of === "alt" ? "alt" : "chart", under: piece.anchor, text, pad }];
  });
  const on = threads.get(slideId) ?? [];
  return on.length === 0 ? lines : withComments(lines, on);
}

/** Every line of the slides' files, in their order. */
export function linesOf({ base, shown, filed: { doc, deck, pieces } }: FiledLayout): Laid[] {
  const from = linesFrom(doc, deck);
  return shown.slides.flatMap((slide, i) => linesOfSlide(from, { slide, pieces }, deck.slides[i]?.key ?? 0, base.slides[i]?.file ?? ""));
}
