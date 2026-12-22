// The words of the body's tables that a column is too narrow for, which Word then breaks inside the word, "Ap" over
// "r" for "Apr", and widths that keep every word whole. Each word is measured at its letters' faces and sizes against
// its cell's width less the margins, in tables of fixed columns: any other Word widens to its words. Only a word that
// has to break is one: not an address or a path, which breaks anywhere, nor a word Word may hyphenate or squeeze, nor
// one of a script that is not measured letter by letter.
import { cellParaProps, mergePara, styleSides, type RunProps, type StyleSheet } from "../styles/index.ts";
import { attr, cellWidth, child, gridWidths, setupOf } from "../wml/index.ts";
import type { Named, WBlock, WCell, WDoc, WPara, WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { elementRange } from "../xml/index.ts";
import { advance, BREAK_AFTER, faceKnown, piecesChars, sideMargins } from "./column-needs.ts";
import { bodyChild, sectionFrom } from "./section.ts";
import { fitted, overBy } from "./table-fit.ts";

export interface BrokenWord {
  /** Its grid column, from 1. */
  readonly column: number;
  readonly word: string;
  /** Its letters on the first line it stands on. */
  readonly first: string;
}
/** A body table with words its columns break; lengths in points. */
export interface BrokenTable {
  /** Its place among the body's tables, from 0. */
  readonly at: number;
  readonly columns: readonly number[];
  readonly words: readonly BrokenWord[];
  /** The width its longest words need side by side, and the page's text. */
  readonly needs: number;
  readonly text: number;
  /** Widths that keep every word whole, together as wide as the table or, where it has to grow, as they need; null for none. */
  readonly widths: readonly number[] | null;
}

type Char = readonly [string, RunProps];
interface Word {
  readonly chars: readonly Char[];
  readonly para: WPara;
}

/** How much wider than its room a word measures that breaks for certain: in a face of known widths, and in another. */
const SURE = 1.01;
const ROUGH = 1.15;
/** No letter is wider than this many ems: a word that fits at that needs no measure. */
const WIDEST = 1.1;
/** A raised or lowered letter is drawn at least this small. */
const RAISED = 0.5;
const TWIPS = 20;
/** A run's size where none is set, in half points. */
const PLAIN = "20";
const LONG = 30;
const ADDRESS = /[@/\\_]/u;
const LETTERS = /^[\p{scx=Latin}\p{scx=Greek}\p{scx=Cyrillic}\p{scx=Common}\p{scx=Inherited}]+$/u;
/** Between two words: a space of any kind, a place a word may end, and a soft hyphen. */
const APART = /[\s\u200B\u00AD]/u;
/** Letters set closer or narrower than their face draws them, in a run's w:spacing, w:w or w:fitText. */
const CLOSER = /<(?:\w+:)?(?:w|fitText)[\s/]|<(?:\w+:)?spacing\b[^>]*\bval="-/u;

const wide = ([ch, p]: Char): number => advance(ch, p) * (p.vert === "sup" || p.vert === "sub" ? RAISED : 1);
const widthOf = (word: readonly Char[]): number => word.reduce((w, c) => w + wide(c), 0);
const textOf = (word: readonly Char[]): string => word.map(([ch]) => ch).join("");

const parasOf = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? parasOf(b.blocks) : []));

/** A cell's words, an address or a path left out; a line ends after a hyphen as at a space. */
function wordsOf(cell: WCell): Word[] {
  return parasOf(cell.blocks).flatMap((para) => {
    const words: Char[][] = [[]];
    for (const c of piecesChars(para.pieces)) {
      if (APART.test(c[0])) words.push([]);
      else words.at(-1)?.push(c);
      if (BREAK_AFTER.has(c[0])) words.push([]);
    }
    return words.flatMap((chars) => {
      const text = textOf(chars);
      return text === "" || text.length > LONG || ADDRESS.test(text) || !LETTERS.test(text) ? [] : [{ chars, para }];
    });
  });
}

/** How far a paragraph's indents carry its lines out of its cell, in twentieths of a point. */
function outdent(sheet: StyleSheet, para: WPara, table: string | null): number {
  const { left = 0, right = 0, first = 0 } = mergePara(cellParaProps(sheet, table, para.styleId), para.para);
  return Math.max(0, -left, -left - first) + Math.max(0, -right);
}

interface Cell {
  readonly cell: WCell;
  /** Its grid column, from 0. */
  readonly column: number;
  /** Its width less its margins, and those, in twentieths of a point. */
  readonly room: number;
  readonly side: number;
  readonly words: readonly Word[];
}

/** The letters of `word` its cell has room for, where it breaks for certain; null where it does not. */
function firstOf(sheet: StyleSheet, table: WTable, c: Cell, { chars, para }: Word): string | null {
  const points = Math.max(...chars.map(([, p]) => Number(p.sz ?? PLAIN) / 2));
  if (chars.length < 2 || chars.length * points * WIDEST * TWIPS <= c.room) return null;
  const sure = chars.every(([, p]) => faceKnown(p)) ? SURE : ROUGH;
  const need = widthOf(chars);
  if (need <= c.room * sure || need <= (c.room + outdent(sheet, para, table.styleId)) * sure) return null;
  let [n, used] = [0, 0];
  for (const x of chars) {
    used += wide(x);
    if (used > c.room) break;
    n++;
  }
  return textOf(chars.slice(0, Math.max(1, n)));
}

/** Whether a cell turns its words, keeps them on one line or squeezes them to fit, so that none has to break. */
const unbroken = (n: Named, cell: WCell): boolean => {
  const pr = child(n, cell.at, "w:tcPr");
  return ["w:textDirection", "w:noWrap", "w:tcFitText"].some((x) => pr >= 0 && child(n, pr, x) >= 0);
};
const closer = (n: Named, cell: WCell): boolean => {
  const { from, to } = elementRange(n.t, cell.at);
  return CLOSER.test(n.t.source.slice(from, to));
};

const fixedColumns = (n: Named, t: WTable): boolean => {
  const layout = child(n, child(n, t.at, "w:tblPr"), "w:tblLayout");
  return layout >= 0 && attr(n, layout, "w", "type") === "fixed";
};

/** The cells of one column each, with their words. */
function cellsOf(sheet: StyleSheet, n: Named, t: WTable, grid: readonly number[]): Cell[] {
  const styled = styleSides(sheet, t.styleId);
  return t.rows.flatMap((r) => {
    if (r.mark?.kind === "del") return [];
    const skip = child(n, child(n, r.at, "w:trPr"), "w:gridBefore");
    let next = skip < 0 ? 0 : (intAttr(n, skip, "w", "val") ?? 0);
    return r.cells.flatMap((cell): Cell[] => {
      const column = next;
      next += cell.span;
      if (cell.span !== 1 || cell.mark?.kind === "del" || unbroken(n, cell)) return [];
      const own = cellWidth(n, cell.at);
      const across = Math.max(grid[column] ?? 0, own?.unit === "dxa" ? own.value : 0);
      const side = sideMargins(n, t.at, cell.at, styled);
      return across <= side ? [] : [{ cell, column, room: across - side, side, words: wordsOf(cell) }];
    });
  });
}

/** Whole points that add up to `total` twentieths, what is over given to the widest. */
function inPoints(widths: readonly number[], total: number): number[] {
  const out = widths.map((w) => Math.floor(w / TWIPS));
  const widest = out.indexOf(Math.max(...out));
  return out.map((w, k) => (k === widest ? w + Math.floor(total / TWIPS) - out.reduce((a, b) => a + b, 0) : w));
}

function brokenTable(wdoc: WDoc, n: Named, t: WTable, at: number): BrokenTable[] {
  const grid = gridWidths(n, t.at);
  const sect = sectionFrom(n, bodyChild(n, t.at));
  if (grid.length === 0 || sect < 0 || !fixedColumns(n, t)) return [];
  const cells = cellsOf(wdoc.sheet, n, t, grid);
  const seen = new Map<string, BrokenWord>();
  for (const c of cells) {
    const broken = c.words.flatMap((w) => {
      const first = firstOf(wdoc.sheet, t, c, w);
      return first === null ? [] : [{ column: c.column + 1, word: textOf(w.chars), first }];
    });
    if (broken.length === 0 || closer(n, c.cell)) continue;
    for (const w of broken) seen.set(`${w.column} ${w.word}`, w);
  }
  if (seen.size === 0) return [];
  const floors = grid.map(() => 0);
  for (const c of cells)
    for (const { chars } of c.words) {
      const need = widthOf(chars) * (chars.every(([, p]) => faceKnown(p)) ? SURE : ROUGH) + c.side;
      floors[c.column] = Math.max(floors[c.column] ?? 0, Math.ceil(need / TWIPS) * TWIPS);
    }
  const { width, margins } = setupOf(n, sect);
  const [total, text] = [grid.reduce((a, b) => a + b, 0), width - margins.left - margins.right];
  const needs = floors.reduce((a, b) => a + b, 0);
  const room = overBy(floors, total) === 0 ? total : needs <= text ? needs : null;
  return [
    {
      at,
      columns: grid.map((w) => w / TWIPS),
      words: [...seen.values()].sort((a, b) => a.column - b.column),
      needs: needs / TWIPS,
      text: text / TWIPS,
      widths: room === null ? null : inPoints(fitted(grid, floors, room), room),
    },
  ];
}

/** The body's tables with a word that a column has to break inside the word, in order. */
export function brokenTables(wdoc: WDoc): BrokenTable[] {
  const body = wdoc.stories.find((s) => s.scope === "body");
  const n = body?.named;
  if (body === undefined || n === undefined || wdoc.hyphenated) return [];
  const tables = body.blocks.flatMap((b) => (b.k === "tbl" ? [b] : []));
  return tables.flatMap((t, at) => (t.rows.every((r) => r.mark?.kind === "del") ? [] : brokenTable(wdoc, n, t, at)));
}
