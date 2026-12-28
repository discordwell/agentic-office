// The lists and values a formula's expressions name: cells of the workbook, wherever a reference, a table or a defined
// name puts them, a list in braces, and values written out.
import type { CellValue } from "@agentic-office/contracts";
import type { CellAt, RangeAt } from "@agentic-office/types";
import { functionName, type FormulaNode, type SheetNames, type Tokens } from "../formula/index.ts";
import { refOf } from "../formula/read.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { sheetNamesOf } from "./ref-cells.ts";
import { rangeOf } from "./ranges.ts";

export type CallNode = Extract<FormulaNode, { readonly kind: "call" }>;
/** Cells of the workbook, or a list the formula holds in braces, row by row. */
export type Source =
  | { readonly kind: "cells"; readonly range: RangeAt }
  | { readonly kind: "braces"; readonly rows: readonly CellValue[][] };
/** What a list's positions run along: down its rows, or across its columns. */
export type Axis = "down" | "across";

export const childrenOf = (n: FormulaNode): readonly FormulaNode[] => {
  switch (n.kind) {
    case "leaf":
    case "array":
      return [];
    case "group":
      return [n.inner];
    case "prefix":
    case "postfix":
      return [n.arg];
    case "binary":
      return [n.left, n.right];
    case "call":
      return n.args.filter((a) => a !== null);
  }
};

/** The node inside any parentheses around it. */
export const inner = (n: FormulaNode): FormulaNode => (n.kind === "group" ? inner(n.inner) : n);

export const heightOf = (s: Source): number =>
  s.kind === "cells" ? s.range.bottom - s.range.top + 1 : s.rows.length;
export const widthOf = (s: Source): number =>
  s.kind === "cells" ? s.range.right - s.range.left + 1 : (s.rows[0]?.length ?? 0);
export const lengthOf = (s: Source): number => Math.max(heightOf(s), widthOf(s));
export const isLine = (s: Source): boolean => heightOf(s) === 1 || widthOf(s) === 1;

/** Its first or last line along the axis. */
export function edgeOf(s: Source, axis: Axis, which: "first" | "last"): Source {
  if (s.kind === "braces") {
    const pick = (row: readonly CellValue[]): CellValue[] => row.slice(which === "first" ? 0 : -1).slice(0, 1);
    const rows = axis === "down" ? s.rows.map(pick) : s.rows.slice(which === "first" ? 0 : -1).slice(0, 1);
    return { ...s, rows };
  }
  const r = s.range;
  const col = which === "first" ? r.left : r.right;
  const row = which === "first" ? r.top : r.bottom;
  return {
    kind: "cells",
    range: axis === "down" ? { ...r, left: col, right: col } : { ...r, top: row, bottom: row },
  };
}

/** A number the formula writes out, a sign before it included; null for anything else. */
export function numberOf(n: FormulaNode, t: Tokens): number | null {
  const x = inner(n);
  if (x.kind === "prefix" && x.op !== "@") {
    const v = numberOf(x.arg, t);
    return v === null ? null : x.op === "-" ? -v : v;
  }
  const k = x.kind === "leaf" ? t.list[x.from] : undefined;
  return k?.kind === "number" ? Number(t.text.slice(k.start, k.end)) : null;
}

const CALLED: Readonly<Record<string, boolean>> = { TRUE: true, FALSE: false };

/** A value the formula writes out: a number, a text, TRUE or FALSE, as TRUE() and FALSE() too; null for anything else. */
export function literalValue(n: FormulaNode, t: Tokens): CellValue | null {
  const number = numberOf(n, t);
  if (number !== null) return { kind: "number", n: number };
  const x = inner(n);
  // LibreOffice writes a workbook's TRUE and FALSE as calls.
  const called = x.kind === "call" && x.args.length === 0 ? CALLED[functionName(x.name)] : undefined;
  if (called !== undefined) return { kind: "bool", b: called };
  const k = x.kind === "leaf" ? t.list[x.from] : undefined;
  if (k?.kind === "string")
    return { kind: "text", s: t.text.slice(k.start + 1, k.end - 1).replaceAll('""', '"') };
  return k?.kind === "bool"
    ? { kind: "bool", b: t.text.slice(k.start, k.end).toUpperCase() === "TRUE" }
    : null;
}

/** The rows of a list in braces, or null where one holds an error or the rows differ in length. */
function bracesOf(n: FormulaNode, t: Tokens): CellValue[][] | null {
  const rows: CellValue[][] = [[]];
  let minus = false;
  for (let i = n.from + 1; i < n.to - 1; i++) {
    const k = t.list[i];
    if (k === undefined || k.kind === "space" || k.kind === "comma") continue;
    const text = t.text.slice(k.start, k.end);
    if (k.kind === "semicolon") rows.push([]);
    else if (k.kind === "op") minus = text === "-";
    else {
      const v = literalValue({ kind: "leaf", from: i, to: i + 1 }, t);
      if (v === null) return null;
      rows.at(-1)?.push(v.kind === "number" && minus ? { kind: "number", n: -v.n } : v);
      minus = false;
    }
  }
  return rows.every((r) => r.length > 0 && r.length === rows[0]?.length) ? rows : null;
}

/** Where the expressions of one workbook's formulas stand. */
export class Places {
  readonly model: WorkbookModel;
  readonly #names: SheetNames;
  readonly #full = new Map<string, boolean>();

  constructor(model: WorkbookModel) {
    this.model = model;
    this.#names = sheetNamesOf(model);
  }

  /** Whether every cell of the range holds a value or a formula. */
  full({ sheet, top, left, bottom, right }: RangeAt): boolean {
    const key = `${sheet}!${top}:${left}:${bottom}:${right}`;
    let known = this.#full.get(key);
    if (known === undefined) {
      const cells = this.model.sheets.find((s) => s.key === sheet)?.cells;
      const holds = (row: number, col: number): boolean => {
        const c = cells?.get(row, col);
        return c !== undefined && (c.formula !== null || c.cached !== null);
      };
      known = true;
      for (let row = top; known && row <= bottom; row++)
        for (let col = left; known && col <= right; col++) known = holds(row, col);
      this.#full.set(key, known);
    }
    return known;
  }

  /** The cells or the braces an expression names, null for one it works out or that ao cannot place. */
  source(n: FormulaNode, t: Tokens, at: CellAt): Source | null {
    const x = inner(n);
    if (x.kind === "array") {
      const rows = bracesOf(x, t);
      return rows === null ? null : { kind: "braces", rows };
    }
    const range = this.range(x, t, at);
    return range === null ? null : { kind: "cells", range };
  }

  /** The cells a reference names. */
  range(n: FormulaNode, t: Tokens, at: CellAt): RangeAt | null {
    const x = inner(n);
    if (x.kind === "postfix" && x.op === "#") return this.#laidFrom(x.arg, t, at);
    if (x.kind === "call" && functionName(x.name) === "ANCHORARRAY") return this.#laidFrom(x.args[0] ?? null, t, at);
    const k = x.kind === "leaf" ? t.list[x.from] : undefined;
    const ref = k?.kind === "ref" ? refOf(k, this.#names) : null;
    return ref === null || ref === "unread" ? null : rangeOf(this.model, this.#names, ref, at);
  }

  /** The cells that the answer of a cell's formula lies over, E2#; two at least where it has as many as it needs. */
  #laidFrom(n: FormulaNode | null, t: Tokens, at: CellAt): RangeAt | null {
    const of = n === null ? null : this.range(n, t, at);
    const f = of === null ? null : (this.cell(of)?.formula ?? null);
    if (of === null || f === null) return null;
    return f.storage === "dynamic_array" && f.spill?.bottom === of.top && f.spill.right === of.left ? { ...of, bottom: of.top + 1 } : (f.spill ?? of);
  }

  /** The first cell of a range as the workbook holds it, null for one it holds none of. */
  cell(r: RangeAt): CellModel | null {
    return this.model.sheets.find((s) => s.key === r.sheet)?.cells.get(r.top, r.left) ?? null;
  }

  /** Whether the expression is several cells, or works with several outside a call of its own. */
  many(n: FormulaNode, t: Tokens, at: CellAt): boolean {
    if (n.kind === "array") return true;
    if (n.kind === "call") return false;
    const r = this.range(n, t, at);
    if (r !== null) return r.top !== r.bottom || r.left !== r.right;
    return childrenOf(n).some((c) => this.many(c, t, at));
  }

  /** The list down to the sheet's last filled cell along the axis, two cells at least where it has two. */
  cut(s: Source, axis: Axis): Source {
    if (s.kind === "braces") return s;
    const used = this.model.sheets.find((x) => x.key === s.range.sheet)?.used ?? null;
    const r = s.range;
    const last = (end: number, first: number, filled: number): number =>
      Math.min(end, Math.max(filled, first + 1));
    const range =
      axis === "down"
        ? { ...r, bottom: last(r.bottom, r.top, used?.bottom ?? 0) }
        : { ...r, right: last(r.right, r.left, used?.right ?? 0) };
    return { kind: "cells", range };
  }
}
