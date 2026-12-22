// What detection and the profiles read of a cell: its value, whether it holds anything, its kind under its
// number format, and whether it can head a column. A formula's value is its cached result.
import type { CellValue } from "@agentic-office/contracts";
import type { XfIndex } from "@agentic-office/types";
import type { CellModel, SheetModel, StyleTable } from "../sml/model.ts";
import { formatKind } from "../sml/numfmt.ts";

export type CellKind = "number" | "date" | "text" | "bool" | "error";

/** The value a person sees: a constant's own, a formula's or a member's cached result, or none. */
export function valueOf(c: CellModel): CellValue | null {
  switch (c.input.kind) {
    case "number":
      return { kind: "number", n: c.input.n };
    case "text":
      return { kind: "text", s: c.input.s };
    case "bool":
      return { kind: "bool", b: c.input.b };
    case "error":
      return { kind: "error", e: c.input.e };
    case "formula":
    case "empty":
      return c.cached;
  }
}

/** It holds a formula, or a value that is not blank text. */
export function isFilled(c: CellModel | undefined): c is CellModel {
  if (c === undefined) return false;
  if (c.input.kind === "formula") return true;
  const v = valueOf(c);
  return v !== null && !(v.kind === "text" && v.s.trim() === "");
}

const kinds = new WeakMap<StyleTable, Map<number, boolean>>();
/** A number under a date or time format reads as a date. */
function dateFormat(styles: StyleTable, xf: XfIndex): boolean {
  let m = kinds.get(styles);
  if (m === undefined) {
    m = new Map();
    kinds.set(styles, m);
  }
  let d = m.get(xf);
  if (d === undefined) {
    const k = formatKind(styles.xf(xf)?.code ?? "General");
    d = k === "date" || k === "time";
    m.set(xf, d);
  }
  return d;
}

/** A filled cell's kind; a formula with no cached value reads as a number. */
export function kindOf(c: CellModel, styles: StyleTable): CellKind {
  const v = valueOf(c);
  if (v === null) return "number";
  if (v.kind === "number") return dateFormat(styles, c.xf) ? "date" : "number";
  return v.kind;
}

const NUMERIC_TEXT = /^[-+(]?\$?\s?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?%?\)?$/u;
const year = (n: number): boolean => Number.isInteger(n) && n >= 1900 && n <= 2100;

/** Text that reads as a number: "1.45", "85,871", "$2500.00", "-12%". Digits with a leading zero, such as "00123"
 * or the unit "($000)", are a code or a label. */
export function numericText(s: string): boolean {
  return /\d/u.test(s) && NUMERIC_TEXT.test(s) && !/(?:^|[^\d.,])0\d/u.test(s);
}

// A column heading: text that is no number, a date, or a year, which government tables often head a column with.
export function isHeading(c: CellModel, styles: StyleTable): boolean {
  const v = valueOf(c);
  if (v === null || (c.input.kind === "formula" && v.kind !== "text")) return false;
  if (v.kind === "text") return !numericText(v.s.trim()) || year(Number(v.s.trim()));
  if (v.kind !== "number") return false;
  return dateFormat(styles, c.xf) || year(v.n);
}

/** A heading that is text: the second row of a header names its columns, it does not number them. */
export function isTextHeading(c: CellModel, styles: StyleTable): boolean {
  return valueOf(c)?.kind === "text" && isHeading(c, styles);
}

/** Its text, trimmed, or null when it holds no text. */
export function textOf(c: CellModel | undefined): string | null {
  if (c === undefined) return null;
  const v = valueOf(c);
  return v?.kind === "text" && v.s.trim() !== "" ? v.s.trim() : null;
}

/** The data rows that hold something in column `col`, top to bottom. */
export function filledRows(sheet: SheetModel, col: number, data: { first: number; last: number }): number[] {
  const rows = Array.from({ length: data.last - data.first + 1 }, (_, k) => data.first + k);
  return rows.filter((row) => isFilled(sheet.cells.get(row, col)));
}
