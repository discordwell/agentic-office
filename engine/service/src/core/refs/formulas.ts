// A formula through one line change, as every holder rewrites one: the formula shifter, or the anchored rule for a
// rule's formula, then rule 6's growth of each reference whose rows are exactly a region's data rows. Growth reads the
// shifted text: those rows have not moved for an insert after them, and have moved down by it for one at the first.
import type { Area, SheetKey } from "@agentic-office/types";
import {
  printWith,
  refText,
  shiftAnchored,
  shiftTokens,
  tokenizeFormula,
  type CellPos,
  type Corner,
  type FormulaSite,
  type RefToken,
  type SheetOrder,
  type Target,
} from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { grownBy, growsIn, inPlace, type Change } from "./span.ts";

export type FormulaShift =
  | {
      readonly ok: true;
      readonly text: string;
      readonly changed: boolean;
      /** Rule 6 grew a reference: the text is not the plain shift. */
      readonly grown: boolean;
      /** The plain shift, before rule 6. */
      readonly plain: string;
      /** Each reference that would become #REF!, as it was written. */
      readonly broken: readonly string[];
    }
  | { readonly ok: false; readonly why: "three_d_reference" | "unparsed" | "gone" };

/** Tab order and names, case-blind, as the shifter reads a prefix. */
export function orderOf(model: WorkbookModel): SheetOrder {
  const keys = new Map(model.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  return {
    key: (name) => keys.get(name.toLowerCase()) ?? null,
    position: (key) => {
      const at = model.sheets.findIndex((s) => s.key === key);
      return at < 0 ? null : at;
    },
  };
}

/** A site for a formula hosted on `host`; a workbook-wide name has no host, so a bare reference in it never moves. */
export const siteOf = (model: WorkbookModel, host: SheetKey | null): FormulaSite => ({
  host: host ?? (-1 as SheetKey),
  sheets: orderOf(model),
});

function onChanged(t: RefToken, site: FormulaSite, c: Change): boolean {
  const p = t.prefix;
  if (p === null) return site.host === c.sheet;
  if (p.book !== null || p.last !== null || p.first === null) return false;
  return site.sheets.key(p.first) === c.sheet;
}

function grownRows(a: Corner, b: Corner, c: Change): readonly [Corner, Corner] | null {
  const g = c.grow;
  if (g === null) return null;
  const [lo, hi] = a.n <= b.n ? [a, b] : [b, a];
  if (grownBy(lo.n - c.delta, hi.n - c.delta, c) === "top") {
    const back: Corner = { n: lo.n - c.delta, abs: lo.abs };
    return a.n <= b.n ? [back, b] : [a, back];
  }
  if (grownBy(lo.n, hi.n, c) !== "end") return null;
  const up: Corner = { n: hi.n + c.delta, abs: hi.abs };
  return a.n <= b.n ? [a, up] : [up, b];
}

/**
 * The rows of a range that a formula in one of the list's own rows reads up to its row or from it on, as a running total
 * does: SUM(B$2:B4) in row 4 ends there also as the last, and begins with a row put in as the first; SUM(B2:B$4) goes on
 * to a row put in as the last. Undefined for a range of another kind. `own`: the formula's row before the change.
 */
function runningRows(a: Corner, b: Corner, c: Change, own: number): readonly [Corner, Corner] | null | undefined {
  const g = c.grow;
  if (g === null || own < g.first || own > g.last) return undefined;
  const isFirst = !inPlace(c) && c.at === g.first;
  const was = (n: number): number => (isFirst ? n - c.delta : n);
  const [lo, hi] = a.n <= b.n ? [a, b] : [b, a];
  const order = (x: Corner, y: Corner): readonly [Corner, Corner] => (lo === a ? [x, y] : [y, x]);
  if (!hi.abs && was(hi.n) === own && lo.abs) return isFirst && was(lo.n) === g.first ? order({ ...lo, n: g.first }, hi) : null;
  if (!lo.abs && was(lo.n) === own && hi.abs && was(hi.n) === g.last) return isFirst ? null : order(lo, { ...hi, n: hi.n + c.delta });
  return undefined;
}

function grownTarget(t: Target, c: Change, own: number | null): Target | null {
  if (t.kind === "area") {
    if (!growsIn(t.a.col.n, t.b.col.n, c)) return null;
    const running = own === null ? undefined : runningRows(t.a.row, t.b.row, c, own);
    const rows = running === undefined ? grownRows(t.a.row, t.b.row, c) : running;
    return rows === null
      ? null
      : { kind: "area", a: { ...t.a, row: rows[0] }, b: { ...t.b, row: rows[1] } };
  }
  if (t.kind === "rows") {
    const rows = grownRows(t.a, t.b, c);
    return rows === null ? null : { kind: "rows", a: rows[0], b: rows[1] };
  }
  return null;
}

/**
 * Rule 6 on a shifted formula: each reference into the changed sheet over exactly the grown rows takes the new ones.
 * `own`: the row before the change of a cell's formula on that sheet.
 */
export function growText(text: string, site: FormulaSite, c: Change, own: number | null = null): string {
  if (c.grow === null || c.axis !== "row" || c.delta <= 0) return text;
  const t = tokenizeFormula(text);
  if (!t.ok) return text;
  return printWith(t.tokens, (ref) => {
    if (!onChanged(ref, site, c)) return null;
    const grown = grownTarget(ref.target, c, own);
    return grown === null ? null : refText(ref.prefix, grown);
  });
}

function finished(
  stored: string,
  shifted: string,
  site: FormulaSite,
  c: Change,
  broken: readonly string[],
  own: number | null = null,
): FormulaShift {
  const text = growText(shifted, site, c, own);
  return {
    ok: true,
    text,
    changed: text !== stored,
    grown: text !== shifted,
    plain: shifted,
    broken,
  };
}

/** Each reference's rows and columns counted, in order; null for a formula the tokenizer cannot read. */
function sizes(text: string): string | null {
  const t = tokenizeFormula(text);
  if (!t.ok) return null;
  return t.tokens.list
    .flatMap((k) => {
      if (k.kind !== "ref") return [];
      const g = k.target;
      if (g.kind === "cell") return ["1x1"];
      if (g.kind === "area")
        return [`${Math.abs(g.a.row.n - g.b.row.n)}x${Math.abs(g.a.col.n - g.b.col.n)}`];
      if (g.kind === "rows" || g.kind === "cols") return [`${g.kind}${Math.abs(g.a.n - g.b.n)}`];
      return [g.kind];
    })
    .join(",");
}

/** A reference of the formula took or lost lines through the change: what it reads may hold other values now. */
export function resized(before: string, after: string): boolean {
  const a = sizes(before);
  return a === null || a !== sizes(after);
}

/** A cell's or a name's formula, as stored, after the change; `own`: the row a cell on the changed sheet had. */
export function shiftStored(stored: string, site: FormulaSite, c: Change, own: number | null = null): FormulaShift {
  const t = tokenizeFormula(stored);
  if (!t.ok) return { ok: false, why: "unparsed" };
  const s = shiftTokens(t.tokens, site, c);
  if (!s.ok) return { ok: false, why: s.why };
  return finished(
    stored,
    s.text,
    site,
    c,
    s.broken.map((b) => b.text),
    site.host === c.sheet && c.axis === "row" ? own : null,
  );
}

/** Whether a reference names lines on the change's axis by their distance from the cell that uses the name. */
function isByDistance(t: Target, c: Change): boolean {
  if (t.kind === "cell") return !(c.axis === "row" ? t.a.row : t.a.col).abs;
  if (t.kind === "area") return c.axis === "row" ? !t.a.row.abs || !t.b.row.abs : !t.a.col.abs || !t.b.col.abs;
  return (t.kind === "rows" && c.axis === "row") || (t.kind === "cols" && c.axis === "col") ? !t.a.abs || !t.b.abs : false;
}

/**
 * A defined name's formula after the change. What it names without a "$" is so far from the cell that uses the name,
 * S!$B1 the cell of its own row, and stays so wherever lines go in or out; the rest moves as a cell's formula does.
 */
export function shiftNamed(stored: string, site: FormulaSite, c: Change): FormulaShift {
  const t = tokenizeFormula(stored);
  if (!t.ok) return { ok: false, why: "unparsed" };
  const held: string[] = [];
  const masked = printWith(t.tokens, (k) => (isByDistance(k.target, c) ? `_ao_held_${held.push(t.tokens.text.slice(k.start, k.end)) - 1}_` : null));
  const r = shiftStored(held.length === 0 ? stored : masked, site, c);
  if (held.length === 0 || !r.ok) return r;
  const back = (text: string): string => text.replaceAll(/_ao_held_(\d+)_/gu, (_, n: string) => held[Number(n)] ?? "");
  return { ...r, text: back(r.text), plain: back(r.plain), changed: back(r.text) !== stored };
}

/**
 * A rule's formula, written for `anchor`, the top-left cell of `ranges` on the site's sheet, after the change; `lands`:
 * the cell they start at then, where they grew.
 */
export function shiftRuleFormula(
  stored: string,
  anchor: CellPos,
  ranges: readonly Area[],
  site: FormulaSite,
  c: Change,
  lands?: CellPos,
): FormulaShift {
  const s = shiftAnchored(stored, anchor, ranges, site, c, lands);
  if (!s.ok) return { ok: false, why: s.why };
  return finished(
    stored,
    s.text,
    site,
    c,
    s.broken.map((b) => b.text),
  );
}
