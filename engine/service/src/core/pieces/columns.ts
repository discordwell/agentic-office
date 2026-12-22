// A table's columns measured by core/fit, for deck.table's sizing and for a read's look flag: a column's natural
// width is its widest cell on one line and its least width its longest word, each with the cell's insets; its body
// width the widest cell under the header; a column of figures holds a figure in every body cell. A column far wider
// than the others for short text is flagged.
import type { FontMetricsSource } from "@agentic-office/contracts";
import { wholeEmu } from "@agentic-office/types";
import { measureParagraph, type Measurer } from "../fit/measure.ts";
import { bodySettings, isUpright } from "../fit/settings.ts";
import { pieceAt, type DeckModel, type SlideModel, type TableCell } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";
import { plainText } from "./text.ts";

/** A table as the fit reads it: the deck, its slide and the table's spTree path. */
export interface Drawn {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly path: readonly number[];
}

/** "£38,600", "71%", "4.1", "(1,200)", "-3", "12k", "$3.2bn": a figure a column lines up on its right. */
const NUMBER = /^[(+\-−]?\s?[£$€¥]?\s?\d[\d,]*(\.\d+)?\s?(%|[kKmMbB]|bn)?\)?$/u;

export const isNumber = (text: string): boolean => NUMBER.test(text.trim());

/** A figure and its unit, "40 crates", "20 kW", "3.5 m²", "18°C": a figure, then one word or sign of a unit. */
const WITH_UNIT = /^(.*\d)(\s?)((?:\p{L}[\p{L}/.]{0,11}|°\p{L})[²³]?)$/u;
const ORDINAL = /^(?:st|nd|rd|th)$/iu;
/** "3 May", "14 Sept": a day, whose month is no unit. */
const MONTH = /^(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?$/iu;

/** The unit of a figure that has one, one and many alike; null for any other text, a code such as "12a" too. */
function unitOf(text: string): string | null {
  const [, figure = "", space = "", unit = ""] = WITH_UNIT.exec(text) ?? [];
  if (!isNumber(figure) || MONTH.test(unit) || (space === "" && (unit.length < 2 || ORDINAL.test(unit)))) return null;
  return unit.toLowerCase().replace(/s$/u, "");
}

/**
 * Whether a column's body cells, its empty ones aside, are figures that line up on the right: numbers, or numbers that
 * all have the same unit after them. Units that differ, as in "3 days" over "2 weeks", would part the digits.
 */
export function areFigures(texts: readonly string[]): boolean {
  if (texts.length === 0) return false;
  if (texts.every(isNumber)) return true;
  const units = new Set(texts.map((t) => unitOf(t.trim())));
  return units.size === 1 && !units.has(null);
}

interface Widths {
  readonly natural: number;
  readonly least: number;
  readonly approximate: boolean;
}

function cellWidths(
  d: Drawn,
  r: number,
  c: number,
  cell: TableCell,
  fonts: FontMetricsSource,
  of: ((pt: number) => number) | null,
): Widths {
  const at = { piece: d.path, cell: [r, c] as const };
  const s = bodySettings(d.deck, d.slide, at, cell.text);
  const pad = s.insets.l + s.insets.r;
  const own = { fonts, scale: 100, faces: new Map() };
  const m: Measurer = of === null ? own : { ...own, size: of };
  let natural = 0;
  let least = 0;
  let approximate = false;
  // Upright words take a line's height across their column each.
  let across = 0;
  for (const [i, para] of cell.text.paragraphs.entries()) {
    const g = measureParagraph(m, d.deck, d.slide, at, para, i);
    approximate ||= g.approximate || g.notComputed !== null;
    across += Math.max(g.emptyLh, ...g.glyphs.map((x) => x.lh));
    let line = 0;
    let word = 0;
    for (const x of g.glyphs) {
      line = x.brk === "forced" ? 0 : line + x.w;
      natural = Math.max(natural, line);
      if (x.brk === "none" || x.brk === "after") {
        word += x.w;
        least = Math.max(least, word);
      }
      if (x.brk !== "none") word = 0;
    }
  }
  if (isUpright(s)) return { natural: across + pad, least: across + pad, approximate };
  return { natural: natural + pad, least: least + pad, approximate };
}

export interface Measured {
  readonly natural: readonly number[];
  readonly least: readonly number[];
  /** Each column's widest cell under the header row, on one line. */
  readonly body: readonly number[];
  /** Each column whose body cells all hold figures, empty cells aside, and at least one does. */
  readonly figures: readonly boolean[];
  readonly approximate: boolean;
}

interface Columns {
  readonly natural: number[];
  readonly least: number[];
  readonly body: number[];
  readonly texts: string[][];
}

/** One unmerged cell's widths taken into its column's; a body cell's text too. */
function took(cols: Columns, c: number, x: Widths, cell: TableCell | null): void {
  cols.natural[c] = Math.max(cols.natural[c] ?? 0, x.natural);
  cols.least[c] = Math.max(cols.least[c] ?? 0, x.least);
  if (cell === null) return;
  cols.body[c] = Math.max(cols.body[c] ?? 0, x.natural);
  const text = cell.text.paragraphs.map(plainText).join(" ").trim();
  if (text !== "") cols.texts[c]?.push(text);
}

/**
 * Each column's natural, least and body widths over its unmerged cells, and its figures; with `of`, of the same words
 * at the size it gives for each one's own.
 */
export function columnWidths(
  d: Drawn,
  fonts: FontMetricsSource,
  of: ((pt: number) => number) | null = null,
): Measured {
  const table = pieceAt(d.slide.pieces, d.path)?.table;
  const n = table?.cols.length ?? 0;
  const zeros = (): number[] => Array.from({ length: n }, () => 0);
  const cols: Columns = {
    natural: zeros(),
    least: zeros(),
    body: zeros(),
    texts: zeros().map(() => []),
  };
  const head = table?.flags.firstRow === true ? 1 : 0;
  let approximate = false;
  for (const [r, row] of (table?.rows ?? []).entries())
    for (const [c, cell] of row.cells.entries()) {
      if (cell.gridSpan > 1 || cell.hMerge || cell.vMerge || c >= n) continue;
      const x = cellWidths(d, r, c, cell, fonts, of);
      approximate ||= x.approximate;
      took(cols, c, x, r < head ? null : cell);
    }
  const figures = cols.texts.map(areFigures);
  return { natural: cols.natural, least: cols.least, body: cols.body, figures, approximate };
}

const IN = 914_400;
export const median = (xs: readonly number[]): number => {
  const s = [...xs].sort((a, b) => a - b);
  const mid = (s.length - 1) / 2;
  return ((s[Math.floor(mid)] ?? 0) + (s[Math.ceil(mid)] ?? 0)) / 2;
};

/**
 * The first column of a table of three or more that is 1.4 times the others' median width or more, whose body text
 * fills under 40% of it, and which is half an inch or more wider than its widest cell needs: a header's width is
 * never flagged. Null when none, or when the table's text cannot be measured.
 */
export function wideColumn(d: Drawn, fonts: FontMetricsSource): LookFlag | null {
  const table = pieceAt(d.slide.pieces, d.path)?.table;
  const cols = table?.cols ?? [];
  if (table == null || cols.length < 3) return null;
  const m = columnWidths(d, fonts);
  if (m.approximate) return null;
  for (const [c, w] of cols.entries()) {
    const others = median(cols.filter((_, k) => k !== c));
    const text = m.body[c] ?? 0;
    if (w < others * 1.4 || text >= w * 0.4 || w - (m.natural[c] ?? 0) < IN / 2) continue;
    const head = table.flags.firstRow ? table.rows[0]?.cells[c] : undefined;
    return {
      flag: "wide_column",
      column: c + 1,
      header: head === undefined ? "" : head.text.paragraphs.map(plainText).join(" ").trim(),
      w,
      text: wholeEmu(text),
      others: wholeEmu(others),
    };
  }
  return null;
}
