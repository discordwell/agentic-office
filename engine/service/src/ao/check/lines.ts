// A document as its reader goes through it, for what two versions of it say differently: its parts, a sheet, a slide, a
// page or the text, each with its lines, and which part and line of the one is which of the other.
import type { FieldModel } from "@agentic-office/contracts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { words as plainWords } from "../../core/contents/parted.ts";
import { sectionProps, setupOf, type ViewBlock } from "../../core/index.ts";
import { drawColor, effectiveRun, layoutOf, masterOf, type ColorContext, type DeckModel, type PieceModel, type SlideModel, type TextAt, type TextBody } from "../../core/pml/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { renderNumber, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { heldBy } from "./book-edits.ts";
import { colsNow, rowsNow } from "./book-rows.ts";
import { bookHolding, sheetsNow, type BookRead } from "./book-things.ts";
import { withBookCharts, withDeckCharts, withWordCharts } from "./chart-parts.ts";
import { bodyLines, bodyWords, deckHolding, every, FOOT, slideName, type DeckRead } from "./deck-things.ts";
import { paired } from "./pairs.ts";
import type { PageModel } from "../../core/pdf/read/index.ts";
import { answerOf, fieldName, pageName, pagesNow, pdfHolding, type PdfRead } from "./pdf-things.ts";
import { slidesNow } from "./slide-pairs.ts";
import { cut, goneFrom, type Holding, type How, type Thing } from "./things.ts";
import { pairedParas, type WordRead } from "./word-read.ts";
import { withoutFilled, wordHolding } from "./word-things.ts";
import { wordsOf, type Look } from "./word-words.ts";

/** What each word shows: "bold", "in #C00000"; one with no text stands for all of a cell, a piece or a column. */
export type Looks = readonly { readonly text: string; readonly marks: readonly string[] }[];
export interface Cell {
  /** What it holds, one form for one content; and what a reader sees of it. */
  readonly key: string;
  readonly shown: string;
  /** Its formula as a person types it; null for none. */
  readonly formula: string | null;
  /** "C7" on a sheet; "" elsewhere. */
  readonly at: string;
  readonly looks: Looks;
}
/** A paragraph, or a row by its cells, each under its column. */
export interface Line {
  /** What it is known by: its words, or what is typed in a sheet's row, which its formulas follow wherever it goes. */
  readonly text: string;
  /** What a reader sees of it. */
  readonly said: string;
  readonly cells: ReadonlyMap<number, Cell> | null;
  /** What stands over a row's columns. */
  readonly heads: ReadonlyMap<number, string>;
  readonly row: number | null;
  /** Whether it stands in a slide's notes. */
  readonly noted: boolean;
  readonly looks: Looks;
}
/** What stands on a part by its own place and look: a slide's piece, a sheet's column. */
export interface Placed {
  /** What it is known by in both files, and what a reader is told. */
  readonly id: string;
  readonly said: string;
  /** Its words: others are not laid beside it. */
  readonly words: string;
  readonly looks: Looks;
  /** Left, top, width and height in points. */
  readonly box: readonly [number, number, number, number];
  /** By how many degrees it is turned. */
  readonly turned?: number;
}
export interface Part {
  /** What it is in its own file: a sheet, a slide, a page, the name of a text. */
  readonly of: unknown;
  readonly name: string;
  readonly lines: readonly Line[];
  readonly placed: readonly Placed[];
  /** A chart, by its data: a row a category, a column a series, which has a line of its own beside. */
  readonly chart?: true;
  /** By how many degrees a page is turned, which puts its lines in another order. */
  readonly turned?: number;
}
export interface LinePairs {
  readonly to: ReadonlyMap<Line, Line>;
  /** The column each column is now; undefined for one that is gone. */
  readonly column: (n: number) => number | undefined;
  /** Whether a line says what it said in other words. */
  readonly isSame?: (was: Line) => boolean;
}
/** What a part, or a row of it, is set to. */
export interface State {
  /** The part, as Part.of. */
  readonly of: unknown;
  readonly at: string;
  /** What is set, by which it is known in both files. */
  readonly key: string;
  /** What it is set to, as it follows the name: "is hidden now". */
  readonly is: string;
  /** The number of the row, for one of a row. */
  readonly each?: string;
}
/** How a kind of file is read this way. */
export interface Lines<R> {
  /** What a part of it is called. */
  readonly part: string;
  readonly parts: (read: R) => readonly Part[];
  /** The part of the new file each of the old one's is. */
  readonly same: (was: R, now: R) => ReadonlyMap<unknown, unknown>;
  readonly pairs: (was: Part, now: Part) => LinePairs;
  /** What the new file has no more that is no line: pictures, charts, comments. */
  readonly gone: (was: R, now: R, how?: How) => readonly Thing[];
  /** All that is no line in the two files, on the homes that the old one names. */
  readonly held: (was: R, now: R) => readonly [Holding, Holding];
  readonly states: (read: R) => readonly State[];
}

const tidy = (t: string): string => t.normalize("NFC").replace(/\s+/gu, " ").trim();
const NO_HEADS: ReadonlyMap<number, string> = new Map();
const line = (text: string): Line => ({ text: tidy(text), said: tidy(text), cells: null, heads: NO_HEADS, row: null, noted: false, looks: [] });
const lines = (texts: readonly string[]): Line[] => texts.map(line).filter((l) => l.text !== "");
const written = (text: string): Cell => ({ key: tidy(text), shown: tidy(text), formula: null, at: "", looks: [] });

/** A table's rows; the first of them stands over the columns of the others. */
function rows(cells: readonly (readonly string[])[]): Line[] {
  const heads = new Map((cells[0] ?? []).map((t, k) => [k, tidy(t)] as const));
  return cells.flatMap((row, n): Line[] => {
    const text = row.map(tidy).filter((t) => t !== "").join(" | ");
    return text === "" ? [] : [{ text, said: text, cells: new Map(row.map((t, k) => [k, written(t)] as const)), heads: n === 0 ? NO_HEADS : heads, row: null, noted: false, looks: [] }];
  });
}

const stays = (n: number): number => n;
/** Lines by their words; a row is no paragraph. */
function byWords(was: Part, now: Part): LinePairs {
  const both = [paired(was.lines.filter((l) => l.cells === null), now.lines.filter((l) => l.cells === null), (l) => l.text), paired(was.lines.filter((l) => l.cells !== null), now.lines.filter((l) => l.cells !== null), (l) => l.text)];
  return { to: new Map(both.flatMap((p) => [...p.to])), column: stays };
}

/** Rows a sheet is read to. */
const ROWS = 20_000;
/** A column's width of one letter, in points. */
const LETTER = 5.25;

const LIKE = 1234.5;

function cellLooks(c: CellModel, { model }: BookRead, shown: string, linked: boolean): Looks {
  const is = model.styles.classOf(c.xf);
  if (is === undefined) return [];
  const { font, fill } = is;
  // Each program gives the words of a link a blue of its own.
  const ink = linked || font.color === null || font.color === "000000" ? [] : [`in #${font.color}`];
  return [{ text: "", marks: [...(font.bold ? ["bold"] : []), ...(font.italic ? ["italic"] : []), ...ink, ...(fill === null || fill === "FFFFFF" ? [] : [`filled #${fill}`]), ...(c.input.kind === "number" ? [`shown as ${shown}`] : c.formula === null ? [] : likeOf(c, model))] }];
}
/** How a formula's cell shows a number, whatever its own is by now. */
function likeOf(c: CellModel, model: WorkbookModel): string[] {
  const shown = renderNumber({ kind: "number", n: LIKE }, model.styles.xf(c.xf)?.code ?? "General", model.date1904);
  return "shown" in shown ? [`shown like ${shown.shown.trim()}`] : [];
}
const columnsOn = (s: SheetModel): Placed[] => {
  const last = Math.min(s.used?.right ?? 0, 60);
  return Array.from({ length: last }, (_, k): Placed => {
    const [col, name] = [s.cols.get(k + 1), columnLetters(k + 1)];
    return { id: name, said: `column ${name}`, words: "", looks: [{ text: "", marks: col?.hidden === true ? ["hidden"] : [] }], box: [0, 0, (col?.size ?? s.defaultWidth) * LETTER, 0] };
  });
};

function sheetLines(s: SheetModel, read: BookRead): Line[] {
  const { model } = read;
  const heads = new Map<number, string>();
  // The last row read, whether a row of its block heads the columns, and whether all of it was bold.
  let [last, isHeaded, wasBold] = [Number.NaN, false, false];
  const linked = ({ at: { row, col } }: CellModel): boolean => s.hyperlinks.some(({ at: h }) => h.top <= row && row <= h.bottom && h.left <= col && col <= h.right);
  return s.cells.rowNumbers().slice(0, ROWS).flatMap((r): Line[] => {
    const cells = s.cells.row(r).flatMap((c) => {
      const held = heldBy(c);
      if (held === null) return [];
      const formula = c.formula === null ? null : `=${c.formula.stored.replace(/_xlfn\.|_xlws\./gu, "").replace(/\b(TRUE|FALSE)\(\)/giu, "$1")}`;
      const key = formula !== null ? formula.replace(/\s/gu, "") : typeof held === "number" ? String(Number(held.toPrecision(12))) : typeof held === "object" && "text" in held ? tidy(held.text) : String(held);
      const shown = tidy(shownText(c, model).shown) || (formula ?? key);
      return key === "" ? [] : [[c.at.col, { key, shown, formula, at: formatA1({ top: r, bottom: r, left: c.at.col, right: c.at.col }, null), looks: cellLooks(c, read, shown, linked(c)) }] as const];
    });
    if (cells.length === 0) return [];
    const [typed, said] = [cells.filter(([, c]) => c.formula === null), cells].map((cs) => cs.map(([, c]) => c.shown).join(" | "));
    const row = { text: typed || (said ?? ""), said: said ?? "", cells: new Map(cells), heads: new Map(heads), row: r, noted: false, looks: [] };
    // The first row of words alone in a block heads the columns under it, and one in bold under a list that is not.
    const isBold = cells.every(([, c]) => c.looks.some((l) => l.marks.includes("bold")));
    if (r !== last + 1) [isHeaded, wasBold] = [false, false];
    if (cells.length > 1 && (!isHeaded || (isBold && !wasBold)) && s.cells.row(r).every((c) => c.formula === null && typeof heldBy(c) !== "number") && cells.every(([, c]) => /\p{L}/u.test(c.shown))) {
      for (const [col, c] of cells) heads.set(col, c.shown);
      isHeaded = true;
    }
    [last, wasBold] = [r, isBold];
    return [row];
  });
}

const hiddenSaid = (hidden: boolean): string => (hidden ? "is hidden now" : "is shown now");
/** What a sheet's row says, by which it is known wherever it stands. */
const rowWords = (s: SheetModel, r: number): string => s.cells.row(r).map((c) => String(heldBy(c) ?? "")).join("|").replace(/^\|+$/u, "");

export const bookLines: Lines<BookRead> = withBookCharts({
  part: "sheet",
  parts: (read) => read.model.sheets.filter((s) => s.kind === "worksheet").map((s) => ({ of: s, name: `sheet "${s.name}"`, lines: sheetLines(s, read), placed: columnsOn(s) })),
  same: (was, now) => sheetsNow(was.model, now.model),
  pairs: (was, now) => {
    const [a, b] = [was.of as SheetModel, now.of as SheetModel];
    const by = rowsNow(a, b);
    const cols = colsNow(a, b, by);
    const at = new Map(now.lines.map((l) => [l.row, l] as const));
    const to = was.lines.flatMap((l) => {
      const n = at.get(by.now.get(l.row ?? 0) ?? null);
      return n === undefined ? [] : [[l, n] as const];
    });
    // A column of formulas alone tells nothing of where it is: it is where it was, unless the others moved.
    const stand = new Set(now.lines.flatMap((l) => [...(l.cells?.keys() ?? [])]));
    return { to: new Map(to), column: (n) => cols.now.get(n) ?? (!cols.moved && stand.has(n) ? n : undefined) };
  },
  gone: (was, now, how) => goneFrom(...bookLines.held(was, now), how),
  held: (was, now) => {
    const still = sheetsNow(was.model, now.model);
    const named = new Map([...still].map(([s, to]) => [to, s.name] as const));
    return [bookHolding(was), bookHolding(now, (s) => named.get(s) ?? s.name)];
  },
  states: ({ model }) => model.sheets.filter((s) => s.kind === "worksheet").flatMap((s): State[] => {
    const on = { of: s, at: `sheet "${s.name}"` };
    const rows = [...Map.groupBy(s.cells.rowNumbers().slice(0, ROWS), (r) => rowWords(s, r))].flatMap(([words, [r, ...more]]) => (words === "" || r === undefined || more.length > 0 ? [] : [{ ...on, key: `row ${words}`, is: hiddenSaid(s.rows.get(r)?.hidden === true), each: String(r) }]));
    return [{ ...on, key: "name", is: `is called "${s.name}" now` }, { ...on, key: "hidden", is: hiddenSaid(s.state !== "visible") }, ...rows];
  }),
});
export const columnName = (n: number): string => columnLetters(n);

const pieceLines = (p: PieceModel): Line[] =>
  p.table === null ? lines(bodyLines(p.text)) : rows(p.table.rows.map((r) => r.cells.map((c) => bodyWords(c.text))));
const EMU = 12_700;
function runLooks(deck: DeckModel, slide: SlideModel, body: TextBody, at: TextAt): Looks {
  return body.paragraphs.flatMap((para, k) => para.runs.flatMap((r, n) => {
    if (r.kind !== "text" || r.text.trim() === "") return [];
    const { sizePt, bold, color } = effectiveRun(deck, slide, at, k, n);
    return r.text.split(/\s+/u).filter((t) => t !== "").map((text) => ({ text, marks: [...(bold ? ["bold"] : []), `in ${sizePt} pt`, `in #${color.rgb}`] }));
  }));
}
function colorsOf(deck: DeckModel, slide: SlideModel): ColorContext | null {
  const [master, layout] = [masterOf(deck, slide), layoutOf(deck, slide)];
  return master === null ? null : { theme: master.theme.colors, map: layout?.clrMapOvr ?? master.clrMap };
}
/** The pieces of a slide by their names, which a program that saves the deck keeps where it numbers them anew. */
function piecesOn(deck: DeckModel, slide: SlideModel): Placed[] {
  const seen = new Map<string, number>();
  return slide.pieces.flatMap((p, k): Placed[] => {
    if (FOOT[p.placeholder?.type ?? ""] !== undefined) return [];
    const n = (seen.get(p.name) ?? 0) + 1;
    seen.set(p.name, n);
    const [words, { x, y, w, h }] = [bodyWords(p.text), p.box];
    // A box of words and a table are as high as a program sets their words.
    const sized = p.table === null && words === "";
    const colours = colorsOf(deck, slide);
    const painted = p.fill === "inherited" ? (p.style?.fill ?? null) : p.fill;
    const fill = { text: "", marks: painted === null || typeof painted === "string" || colours === null ? [] : [`filled #${drawColor(painted, colours).rgb}`] };
    return [{ ...{ id: `${p.name} ${n}`, words, said: words === "" ? `"${p.name}"` : `"${cut(words, 40)}"` }, looks: [...(p.text === null ? [] : runLooks(deck, slide, p.text, { piece: [k] })), fill], box: sized ? [x / EMU, y / EMU, w / EMU, h / EMU] : [x / EMU, y / EMU, 1, 1], turned: Math.round(p.rotation) % 360 }];
  });
}
const slideLines = (s: SlideModel): Line[] => [
  ...every(s.pieces).filter((p) => FOOT[p.placeholder?.type ?? ""] === undefined).flatMap(pieceLines),
  ...lines(bodyLines(s.notes?.body ?? null)).map((l) => ({ ...l, noted: true })),
];

export const deckLines: Lines<DeckRead> = withDeckCharts({
  part: "slide",
  parts: ({ deck }) => deck.slides.map((s) => ({ of: s, name: slideName(deck, s), lines: slideLines(s), placed: piecesOn(deck, s) })),
  same: (was, now) => slidesNow(was, now).to,
  pairs: byWords,
  gone: (was, now, how) => goneFrom(...deckLines.held(was, now), how),
  held: (was, now) => {
    const back = new Map([...slidesNow(was, now).to].map(([o, n]) => [n, o] as const));
    return [deckHolding(was, (s) => slideName(was.deck, s)), deckHolding(now, (s) => slideName(back.has(s) ? was.deck : now.deck, back.get(s) ?? s))];
  },
  states: ({ deck }) => deck.slides.map((s) => ({ of: s, at: slideName(deck, s), key: "hidden", is: hiddenSaid(s.hidden) })),
});

const FIELD = /⟦field [^⟧]*⟧/gu;
const wordsAt = (b: ViewBlock | undefined): string => (b?.body.k === "text" ? plainWords(b.body.text.replace(FIELD, "")) : "");
/** What stands beside a Word file's text, by the scope of its story. */
const BESIDE: readonly (readonly [RegExp, string])[] = [
  [/^hdr/u, "the header"],
  [/^ftr/u, "the footer"],
  [/^fn$/u, "the footnotes"],
  [/^en$/u, "the endnotes"],
];

const marksOf = (l: Look): string[] => [
  ...(l.bold ? ["bold"] : []),
  ...(l.italic ? ["italic"] : []),
  ...(l.underlined ? ["underlined"] : []),
  ...(l.struck ? ["struck out"] : []),
  ...(l.colour === "" ? [] : [`in #${l.colour}`]),
  ...(l.highlight === "" ? [] : [`highlighted ${l.highlight}`]),
];

function textLines(read: WordRead): Line[] {
  const blocks = read.view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const tables = new Map<number, string[][]>();
  for (const b of blocks)
    if (b.body.k === "row") {
      const cells = b.body.cells.map((held) => held.map((i) => wordsAt(blocks[i])).filter((t) => t !== "").join("\n"));
      tables.set(b.body.table, [...(tables.get(b.body.table) ?? []), cells]);
    }
  const texts = read.paras.filter((p) => !p.cell).flatMap((p) => lines([p.words]).map((l) => ({ ...l, looks: wordsOf(p).map(({ text, look }) => ({ text, marks: marksOf(look) })) })));
  return [...texts, ...[...tables.values()].flatMap(rows)];
}

const INCH = 1440;
const inches = (twips: number): string => String(Number((twips / INCH).toFixed(1)));
/** The paper and the margins of a file whose sections share them. */
function pageStates({ view }: WordRead): State[] {
  const body = view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const setups = body === undefined ? [] : sectionProps(body).map((at) => setupOf(body, at));
  const one = (key: string, all: readonly string[]): State[] => (new Set(all).size === 1 ? [{ of: "the text", at: "the page", key, is: all[0] ?? "" }] : []);
  return [
    ...one("paper", setups.map((s) => `is ${inches(s.width)} by ${inches(s.height)} in now`)),
    ...one("margins", setups.map(({ margins: m }) => `has margins of ${inches(m.left)} in at the left and ${inches(m.right)} in at the right now`)),
  ];
}

export const wordLines: Lines<WordRead> = withWordCharts({
  part: "text",
  parts: (read) => [
    { of: "the text", name: "the text", lines: textLines(read), placed: [] },
    ...BESIDE.map(([is, name]): Part => {
      const texts = read.view.stories.filter((s) => is.test(s.scope)).flatMap((s) => s.blocks.map(wordsAt).map(tidy));
      // One header for each kind of page, all alike, is one.
      return { of: name, name, lines: lines([...new Set(texts)]), placed: [] };
    }),
  ],
  same: () => new Map(["the text", ...BESIDE.map(([, name]) => name)].map((n) => [n, n])),
  pairs: byWords,
  gone: (was, now, how) => {
    const [had, has] = wordLines.held(was, now);
    return goneFrom(withoutFilled(had, has), has, how);
  },
  held: (was, now) => [wordHolding(was, null), wordHolding(now, { was, pairs: pairedParas(was, now) })],
  states: pageStates,
});

const FORM = "the form";
/** What a field asks for as its maker wrote it, where that is short, rather than the words that stand nearest to it. */
const asks = (f: FieldModel): string => tidy(f.tooltip !== null && f.tooltip.length <= 60 ? f.tooltip : fieldName(f));
/** A cell of a part, by the names they have in one version of the file: by it two findings know that they speak of the same. */
export const placeOf = (part: string, at: string): string => `${part} ${at}`;
/** The words of a field's line of the form, its place in the same way: what it asks for, and its answer. */
export const answerLine = (f: FieldModel): string => `${asks(f)} | ${answerOf(f)}`;
/** How most of a page's lines lie as it is shown: a program that saves it may write the same page turned the other way about. */
function lieOf(p: PageModel): number {
  const by = [...Map.groupBy(p.lines, (l) => l.dir)].toSorted((a, b) => b[1].length - a[1].length);
  return by[0]?.[0] ?? 0;
}
const LIES: Readonly<Record<number, string>> = { 0: "stands upright now", 90: "is turned on its side now", 180: "stands upside down now", 270: "is turned on its side now" };
export const pdfLines: Lines<PdfRead> = {
  part: "page",
  parts: ({ model }) => [
    ...model.pages.map((p) => ({ of: p, name: pageName(model, p), lines: lines(p.lines.map((l) => l.text)), placed: [], turned: lieOf(p) })),
    {
      ...{ of: FORM, name: FORM, placed: [] },
      lines: (model.form?.fields ?? []).map((f): Line => {
        const [name, answer] = [asks(f), answerOf(f)];
        return { text: answerLine(f), said: `${name}: ${answer}`, cells: new Map([[0, written(name)], ...(answer === "" ? [] : [[1, written(answer)] as const])]), heads: NO_HEADS, row: null, noted: false, looks: [] };
      }),
    },
  ],
  same: (was, now) => new Map<unknown, unknown>([...pagesNow(was.model, now.model).to, [FORM, FORM]]),
  pairs: byWords,
  gone: (was, now, how) => goneFrom(...pdfLines.held(was, now), how),
  held: (was, now) => {
    const back = new Map([...pagesNow(was.model, now.model).to].map(([o, n]) => [n, o] as const));
    return [pdfHolding(was, (p) => pageName(was.model, p)), pdfHolding(now, (p) => (back.has(p) ? pageName(was.model, back.get(p) ?? p) : pageName(now.model, p)))];
  },
  states: ({ model }) => model.pages.flatMap((p) => (p.lines.length === 0 ? [] : [{ of: p, at: pageName(model, p), key: "turned", is: LIES[lieOf(p)] ?? "" }])),
};
