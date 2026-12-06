// A formula's references resolved to absolute cell sets, so two formulas compare by what they read, not by their
// text. Unqualified references take the host sheet; defined names and structured references resolve through the
// workbook's own names and tables (ECMA-376 Part 1, Microsoft's "Using structured references with Excel tables").
// A space intersects, and `:` between two references spans both.
import { areaName } from "../reader/a1.ts";
import type { Area } from "../reader/model.ts";
import type { Context } from "./context.ts";
import { parse, type Node } from "./parse.ts";
import { tableArea } from "./structured.ts";
import { FormulaError, type Prefix, type RefToken, type Token } from "./tokens.ts";

export interface SheetArea extends Area {
  readonly book: string | null;
  readonly sheet: string;
  /** A 3-D reference's last sheet. */
  readonly sheetTo: string | null;
}

export interface Reads {
  readonly parsed: boolean;
  readonly error: string | null;
  /** Each reference in order of appearance, resolved: "Sheet1!A1:B2", "Sales:Marketing!B3", "[1]Data!C4",
   * "Sheet1!#REF!"; "name:X" or "table:T[...]" when the context cannot resolve it. */
  readonly refs: readonly string[];
  /** The cells read: every reference resolved, intersections taken, a `:` between references spanned. */
  readonly areas: readonly SheetArea[];
  /** Function names in order of first use, upper case, without `_xlfn.`, `_xlws.` or `_xludf.`. */
  readonly functions: readonly string[];
  /** The same names as stored, prefixes kept: Excel reads XLOOKUP stored without `_xlfn.` as #NAME?. */
  readonly storedFunctions: readonly string[];
  /** It reads cells it computes, through INDIRECT, OFFSET or a spill reference. */
  readonly dynamic: boolean;
}

const DYNAMIC = new Set(["INDIRECT", "OFFSET", "ANCHORARRAY"]);
const MAX_DEPTH = 8;

const FILE_PREFIX = /^(?:_xlfn\.|_xlws\.|_xludf\.)+/i;
export const functionName = (raw: string): string => raw.replace(FILE_PREFIX, "").toUpperCase();
/** A function's name with its stored prefixes, which change what Excel reads; only case is folded. */
export function storedName(raw: string): string {
  const prefix = FILE_PREFIX.exec(raw)?.[0] ?? "";
  return `${prefix.toLowerCase()}${raw.slice(prefix.length).toUpperCase()}`;
}

export function areaText(a: SheetArea): string {
  const book = a.book === null ? "" : `[${a.book}]`;
  const sheets = a.sheetTo === null ? a.sheet : `${a.sheet}:${a.sheetTo}`;
  return `${book}${sheets}!${a.top === 0 ? "#REF!" : areaName(a)}`;
}

function sheetOf(
  prefix: Prefix | null,
  ctx: Context,
): Pick<SheetArea, "book" | "sheet" | "sheetTo"> {
  return {
    book: prefix?.book ?? null,
    sheet: prefix?.sheet ?? ctx.sheet,
    sheetTo: prefix?.sheetTo ?? null,
  };
}

function refArea(ref: RefToken, ctx: Context): SheetArea {
  const where = sheetOf(ref.prefix, ctx);
  if (ref.kind === "error") return { ...where, top: 0, left: 0, bottom: 0, right: 0 };
  return {
    ...where,
    top: Math.min(ref.r1, ref.r2),
    left: Math.min(ref.c1, ref.c2),
    bottom: Math.max(ref.r1, ref.r2),
    right: Math.max(ref.c1, ref.c2),
  };
}

interface Found {
  readonly refs: string[];
  readonly areas: SheetArea[];
  dynamic: boolean;
}

function nameAreas(
  t: Extract<Token, { kind: "name" }>,
  ctx: Context,
  depth: number,
  out: Found,
): SheetArea[] {
  // LET and LAMBDA parameters are stored as _xlpm. names, and name no cells.
  if (/^_xlpm\./i.test(t.name)) return [];
  const want = t.name.toLowerCase();
  const scope = t.prefix?.sheet ?? ctx.sheet;
  const defs = (ctx.names ?? []).filter((n) => n.name.toLowerCase() === want);
  const def = defs.find((n) => n.scope === scope) ?? defs.find((n) => n.scope === null);
  // A table's name alone is its data rows (Microsoft, "Using structured references with Excel tables").
  const table = (ctx.tables ?? []).find((d) => d.name.toLowerCase() === want);
  if (def === undefined && table !== undefined && t.prefix === null)
    return leafAreas(
      { kind: "table", text: t.text, prefix: null, table: t.name, spec: "[]" },
      ctx,
      depth,
      out,
    );
  if (def === undefined || depth >= MAX_DEPTH) {
    out.refs.push(`name:${t.name}`);
    return [];
  }
  const inner = collect(def.formula, { ...ctx, sheet: def.scope ?? ctx.sheet }, depth + 1);
  out.refs.push(...inner.refs);
  out.dynamic ||= inner.dynamic;
  return inner.areas;
}

function leafAreas(t: Token, ctx: Context, depth: number, out: Found): SheetArea[] {
  if (t.kind === "ref") {
    const a = refArea(t.ref, ctx);
    out.refs.push(areaText(a));
    return [a];
  }
  if (t.kind === "name") return nameAreas(t, ctx, depth, out);
  if (t.kind === "table") {
    const hit = tableArea(t, ctx);
    if (hit === null) {
      out.refs.push(`table:${t.text}`);
      return [];
    }
    const a: SheetArea = { book: null, sheetTo: null, ...hit };
    out.refs.push(areaText(a));
    return [a];
  }
  return [];
}

function intersect(l: readonly SheetArea[], r: readonly SheetArea[]): SheetArea[] {
  return l.flatMap((a) =>
    r.flatMap((b) => {
      if (a.sheet !== b.sheet || a.book !== b.book || a.sheetTo !== b.sheetTo) return [];
      const top = Math.max(a.top, b.top);
      const left = Math.max(a.left, b.left);
      const bottom = Math.min(a.bottom, b.bottom);
      const right = Math.min(a.right, b.right);
      return top <= bottom && left <= right ? [{ ...a, top, left, bottom, right }] : [];
    }),
  );
}

function span(l: readonly SheetArea[], r: readonly SheetArea[]): SheetArea[] {
  const all = [...l, ...r];
  const first = all[0];
  if (first === undefined || !all.every((a) => a.sheet === first.sheet && a.top > 0)) return all;
  return [
    {
      ...first,
      top: Math.min(...all.map((a) => a.top)),
      left: Math.min(...all.map((a) => a.left)),
      bottom: Math.max(...all.map((a) => a.bottom)),
      right: Math.max(...all.map((a) => a.right)),
    },
  ];
}

interface Fns {
  readonly bare: string[];
  readonly stored: string[];
}

function walk(n: Node, ctx: Context, depth: number, out: Found, fns: Fns): SheetArea[] {
  switch (n.k) {
    case "leaf":
      return leafAreas(n.t, ctx, depth, out);
    case "array":
      return [];
    case "call": {
      const name = functionName(n.name);
      const stored = storedName(n.name);
      if (!fns.bare.includes(name)) fns.bare.push(name);
      if (!fns.stored.includes(stored)) fns.stored.push(stored);
      if (DYNAMIC.has(name)) out.dynamic = true;
      return n.args.flatMap((a) => (a === null ? [] : walk(a, ctx, depth, out, fns)));
    }
    case "unary":
      return walk(n.arg, ctx, depth, out, fns);
    case "postfix": {
      if (n.op === "#") out.dynamic = true;
      return walk(n.arg, ctx, depth, out, fns);
    }
    case "union":
      return n.items.flatMap((i) => walk(i, ctx, depth, out, fns));
    case "binary": {
      const l = walk(n.l, ctx, depth, out, fns);
      const r = walk(n.r, ctx, depth, out, fns);
      if (n.op === " ") return intersect(l, r);
      if (n.op === ":") return span(l, r);
      return [...l, ...r];
    }
  }
}

interface Collected extends Found {
  readonly functions: Fns;
}

function collect(formula: string, ctx: Context, depth: number): Collected {
  const { tree } = parse(formula);
  const out: Found = { refs: [], areas: [], dynamic: false };
  const functions: Fns = { bare: [], stored: [] };
  out.areas.push(...walk(tree, ctx, depth, out, functions));
  return { ...out, dynamic: out.dynamic, functions };
}

/** What a formula reads. A formula that does not parse reads nothing and says why. */
export function readsOf(formula: string, ctx: Context): Reads {
  try {
    const c = collect(formula, ctx, 0);
    const seen = new Set<string>();
    const areas = c.areas.filter((a) => {
      const key = areaText(a);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    return {
      parsed: true,
      error: null,
      refs: c.refs,
      areas,
      functions: c.functions.bare,
      storedFunctions: c.functions.stored,
      dynamic: c.dynamic,
    };
  } catch (error) {
    if (!(error instanceof FormulaError)) throw error;
    return {
      parsed: false,
      error: error.message,
      refs: [],
      areas: [],
      functions: [],
      storedFunctions: [],
      dynamic: false,
    };
  }
}
