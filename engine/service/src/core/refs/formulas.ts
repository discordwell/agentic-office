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
  translateFormula,
  type CellPos,
  type Corner,
  type FormulaSite,
  type RefToken,
  type SheetOrder,
  type Target,
} from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { grownBy, growsIn, shiftArea, type Change } from "./span.ts";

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

function grownTarget(t: Target, c: Change): Target | null {
  if (t.kind === "area") {
    if (!growsIn(t.a.col.n, t.b.col.n, c)) return null;
    const rows = grownRows(t.a.row, t.b.row, c);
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

/** Rule 6 on a shifted formula: each reference into the changed sheet over exactly the grown rows takes the new ones. */
export function growText(text: string, site: FormulaSite, c: Change): string {
  if (c.grow === null || c.axis !== "row" || c.delta <= 0) return text;
  const t = tokenizeFormula(text);
  if (!t.ok) return text;
  return printWith(t.tokens, (ref) => {
    if (!onChanged(ref, site, c)) return null;
    const grown = grownTarget(ref.target, c);
    return grown === null ? null : refText(ref.prefix, grown);
  });
}

function finished(
  stored: string,
  shifted: string,
  site: FormulaSite,
  c: Change,
  broken: readonly string[],
): FormulaShift {
  const text = growText(shifted, site, c);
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

/** A cell's or a name's formula, as stored, after the change. */
export function shiftStored(stored: string, site: FormulaSite, c: Change): FormulaShift {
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
  );
}

/**
 * A rule's formula where lines put in right at the start of its first range join it: the range begins at a new cell, for
 * which the formula says what it said for the first cell before, so what it names by its distance keeps that distance.
 * Null where the range does not grow there.
 */
export function atNewStart(stored: string, anchor: CellPos, first: Area, site: FormulaSite, c: Change): FormulaShift | null {
  if (c.sheet !== site.host || c.delta <= 0) return null;
  const rows = c.axis === "row";
  const now = shiftArea(first, c);
  if (now === null || c.at !== (rows ? first.top : first.left) || now.top !== first.top || now.left !== first.left) return null;
  // Its last cell is the one whose references all lie where the new lines move them.
  const last = { row: rows ? first.bottom : anchor.row, col: rows ? anchor.col : first.right };
  const there = translateFormula(stored, anchor, last);
  const moved = there === null || there.offGrid > 0 ? null : tokenizeFormula(there.text);
  const s = moved?.ok === true ? shiftTokens(moved.tokens, site, c) : null;
  if (s?.ok !== true || s.broken.length > 0) return null;
  const back = translateFormula(s.text, { row: last.row + (rows ? c.delta : 0), col: last.col + (rows ? 0 : c.delta) }, anchor);
  return back === null ? null : finished(stored, back.offGrid > 0 ? stored : back.text, site, c, []);
}

/** A rule's formula, written for `anchor`, the top-left cell of `ranges` on the site's sheet, after the change. */
export function shiftRuleFormula(
  stored: string,
  anchor: CellPos,
  ranges: readonly Area[],
  site: FormulaSite,
  c: Change,
): FormulaShift {
  const s = shiftAnchored(stored, anchor, ranges, site, c);
  if (!s.ok) return { ok: false, why: s.why };
  return finished(
    stored,
    s.text,
    site,
    c,
    s.broken.map((b) => b.text),
  );
}
