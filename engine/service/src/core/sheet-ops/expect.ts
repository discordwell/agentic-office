// expect, what the write read. An empty cell matches "" or null or no expect. A number cell matches the number or
// the text it shows, parsed back through its format: 91500, "91,500" and "$91,500" all match 91500 shown as
// $#,##0. A text cell matches after look-alike folding, never across letter case. A formula cell matches its
// formula text (names folded to upper case, spaces outside strings ignored, "$" counted), its group's pattern, or
// the value it shows. A range matches one value every cell matches, or a matrix of its shape.
import type { CellValue } from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import type { CellAt, Expect, RangeAt } from "@agentic-office/types";
import { relativeForm, shownFormula, tokenizeFormula } from "../formula/index.ts";
import {
  renderNumber,
  type CellModel,
  type FormulaGroup,
  type WorkbookModel,
} from "../sml/index.ts";
import { dateSerial } from "./values.ts";

export type Scalar = number | string | boolean | null;

export interface ExpectView {
  readonly model: WorkbookModel;
  /** The group of the cell's column, when its region has one. */
  readonly group: FormulaGroup | null;
}

/** The value a cell shows: a constant's, or a formula's or a member's cached result; null when empty. */
export function contentOf(c: CellModel | undefined): CellValue | null {
  if (c === undefined) return null;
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

export function isEmpty(c: CellModel | undefined): boolean {
  return c === undefined || (c.input.kind === "empty" && c.cached === null);
}

/** Shown text read back as a number: "$91,500", "4.5%", "(1,200)". */
function shownNumber(s: string): number | null {
  let t = s.trim().replace(/\s/gu, "");
  let sign = 1;
  if (/^\(.*\)$/u.test(t)) [t, sign] = [t.slice(1, -1), -1];
  const pct = t.endsWith("%");
  t = t.replace(/%$/u, "").replace(/[$,]/gu, "");
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/u.test(t)) return null;
  const n = sign * Number(t);
  return pct ? n / 100 : n;
}

function shown(n: number, code: string, date1904: boolean): string | null {
  const r = renderNumber({ kind: "number", n }, code, date1904);
  return "shown" in r ? r.shown : null;
}

function numberMatches(n: number, e: Scalar, code: string, date1904: boolean): boolean {
  const here = shown(n, code, date1904);
  const same = (x: number): boolean =>
    Math.abs(x - n) <= 1e-9 * Math.max(1, Math.abs(n)) ||
    (here !== null && shown(x, code, date1904) === here);
  if (typeof e === "number") return same(e);
  if (typeof e !== "string") return false;
  if (here !== null && e.trim() === here.trim()) return true;
  const x = shownNumber(e) ?? dateSerial(e, date1904);
  return x !== null && same(x);
}

const fold = (s: string): string => foldLookalikes(s).folded;

export function valueMatches(v: CellValue, e: Scalar, code: string, date1904: boolean): boolean {
  switch (v.kind) {
    case "number":
      return numberMatches(v.n, e, code, date1904);
    case "text":
      return typeof e === "string" && fold(e) === fold(v.s);
    case "bool":
      return (
        e === v.b || (typeof e === "string" && e.trim().toUpperCase() === (v.b ? "TRUE" : "FALSE"))
      );
    case "error":
      return typeof e === "string" && e.trim().toUpperCase() === v.e;
  }
}

/** A formula with spaces outside strings dropped and everything else but strings in upper case. */
export function normalFormula(text: string): string | null {
  const body = text.replace(/^=/u, "");
  const t = tokenizeFormula(body);
  if (!t.ok) return null;
  return t.tokens.list
    .map((k) => {
      const raw = body.slice(k.start, k.end);
      return k.kind === "space" ? "" : k.kind === "string" ? raw : raw.toUpperCase();
    })
    .join("");
}

function formulaMatches(c: CellModel, e: string, v: ExpectView): boolean {
  const f = c.formula;
  if (f === null) return false;
  const sent = e.replaceAll("{r}", String(c.at.row));
  const mine = normalFormula(shownFormula(f.stored));
  const theirs = normalFormula(sent);
  if (mine !== null && mine === theirs) return true;
  const g = v.group;
  if (g === null || f.relative !== g.relative) return false;
  return (
    relativeForm(sent.replace(/^=/u, ""), { row: g.first.row, col: g.first.col }) === g.relative
  );
}

export function cellMatches(c: CellModel | undefined, e: Scalar, v: ExpectView): boolean {
  if (e === null || e === "") return isEmpty(c);
  if (c === undefined || isEmpty(c)) return false;
  if (typeof e === "string" && e.startsWith("=") && c.formula !== null && formulaMatches(c, e, v))
    return true;
  const value = contentOf(c);
  const code = v.model.styles.xf(c.xf)?.code ?? "General";
  return value !== null && valueMatches(value, e, code, v.model.date1904);
}

/** The expect a cell of the range answers to: the one value, or its place in the matrix; undefined off its shape. */
export function expectAt(e: Expect | undefined, range: RangeAt, at: CellAt): Scalar | undefined {
  if (e === undefined) return undefined;
  if (!Array.isArray(e)) return e as Scalar;
  const rows = e as readonly (readonly Scalar[])[];
  const width = range.right - range.left + 1;
  if (rows.length !== range.bottom - range.top + 1 || rows.some((r) => r.length !== width))
    return undefined;
  return rows[at.row - range.top]?.[at.col - range.left];
}
