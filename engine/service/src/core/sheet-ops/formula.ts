// A formula an operation writes: it must parse, call only functions Excel has, and name only names and sheets the
// workbook has. A new dynamic-array function is refused but a lookup of one value (lookup-shape.ts), and a range where
// an argument or the formula's top takes one value is refused, because a formula written with no cm is a legacy one that
// Excel would intersect to one row. Function names in lower case or with the file's prefix, and unquoted sheet names
// with spaces, are repaired.
import {
  argKind,
  FUNCTION_CATALOG,
  type RefusalReason,
  type SheetReceiptNote,
} from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { byNearness } from "../constructs/bookmarks.ts";
import { callsOf, type Call } from "../formula/calls.ts";
import {
  functionName,
  storedFormula,
  tokenizeFormula,
  type Token,
  type Tokens,
} from "../formula/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { miscounted } from "./argument-counts.ts";
import { pastLimit } from "./formula-limits.ts";
import { lookupsOf } from "./lookup-shape.ts";
import { Tables, type TablesComing } from "./own-table.ts";
import { conditionOverRange, reckonedRange } from "./reckoned-range.ts";
import { tableReferences } from "./table-refs.ts";
import { noRange } from "./tested-ranges.ts";

export type CheckedFormula =
  | { readonly ok: true; readonly stored: string; readonly notes: readonly SheetReceiptNote[] }
  | { readonly ok: false; readonly reason: RefusalReason };

const OPERATORS = new Set(["SINGLE", "ANCHORARRAY"]);
const BINDERS = new Set(["LET", "LAMBDA"]);
const NAMES = [...FUNCTION_CATALOG.functions.keys()];

/** An unquoted sheet name with a space before "!", for a sheet the workbook has: quoted. */
function quoteSheets(body: string, model: WorkbookModel): string {
  let out = body;
  for (const s of model.sheets) {
    if (!/\s/u.test(s.name) || s.name.includes("'")) continue;
    const plain = new RegExp(
      `(^|[^'\\w])(${s.name.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")})!`,
      "giu",
    );
    out = out.replace(plain, (_m, lead: string, name: string) => `${lead}'${name}'!`);
  }
  return out;
}

/** Function names a catalog entry has, in upper case and with no prefix, which storedFormula adds as the file has it. */
function plainFunctions(t: Tokens): string {
  let out = "";
  let at = 0;
  for (const k of t.list) {
    if (k.kind !== "func") continue;
    const name = functionName(k.name);
    if (!FUNCTION_CATALOG.functions.has(name) || k.name === name) continue;
    out += t.text.slice(at, k.start) + name;
    at = k.end;
  }
  return out + t.text.slice(at);
}

const sheetOf = (model: WorkbookModel, name: string): SheetModel | undefined =>
  model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());

function worksheetNames(model: WorkbookModel): string[] {
  return model.sheets.filter((s) => s.kind === "worksheet").map((s) => s.name);
}

/** The workbook's tables by name. */
const tablesOf = (model: WorkbookModel): string[] =>
  model.sheets.flatMap((s) => s.tables.map((t) => t.name));

const NONE: TablesComing = new Map();

/**
 * The name a reference reads that the workbook does not have: a table's, which `coming`, the tables the same batch
 * makes, may have; or a defined name's or a table's, a workbook name or one scoped to `scope`, the host or the sheet
 * the reference names. `binds`: the formula names values of its own.
 */
function lackedBy(
  k: Extract<Token, { kind: "ref" }>,
  model: WorkbookModel,
  scope: SheetModel | undefined,
  binds: boolean,
  coming: TablesComing,
): string | null {
  const t = k.target;
  const name = t.kind === "structured" ? t.table : t.kind === "name" && !binds ? t.name : "";
  const n = name.toLowerCase();
  if (n === "" || tablesOf(model).some((x) => x.toLowerCase() === n)) return null;
  if (t.kind === "structured") return coming.has(n) ? null : name;
  return model.names.some(
    (d) => d.name.toLowerCase() === n && (d.scope === null || d.scope === scope?.key),
  )
    ? null
    : name;
}

/** The first token a check refuses, in reading order. */
function refusedToken(
  t: Tokens,
  model: WorkbookModel,
  host: SheetModel,
  at: string,
  coming: TablesComing,
  ofTable: (k: Token) => RefusalReason | null,
): RefusalReason | null {
  const binds = t.list.some((k) => k.kind === "func" && BINDERS.has(functionName(k.name)));
  for (const k of t.list) {
    if (k.kind === "func") {
      const name = functionName(k.name);
      if (OPERATORS.has(name) || FUNCTION_CATALOG.functions.has(name)) continue;
      return { code: "function_unknown", at, name, nearest: byNearness(name, NAMES).slice(0, 3) };
    }
    if (k.kind !== "ref") continue;
    if (k.prefix?.book != null)
      return {
        code: "formula_invalid",
        at,
        formula: t.text,
        position: k.start,
        problem: "another workbook's reference",
      };
    const first = k.prefix?.first ?? null;
    for (const name of [first, k.prefix?.last ?? null])
      if (name !== null && sheetOf(model, name) === undefined)
        return {
          code: "sheet_not_found",
          sheet: name,
          candidates: byNearness(name, worksheetNames(model)),
        };
    const scope = first === null ? host : sheetOf(model, first);
    const lacked = lackedBy(k, model, scope, binds, coming);
    if (lacked !== null) {
      const names = k.target.kind === "structured" ? [] : model.names.map((d) => d.name);
      const nearest = byNearness(lacked, [...names, ...tablesOf(model)]).slice(0, 3);
      const table = k.target.kind === "structured" ? ({ table: true } as const) : {};
      return { code: "name_unknown", at, name: lacked, nearest, ...table };
    }
    const part = ofTable(k);
    if (part !== null) return part;
  }
  return null;
}

/** Whether a reference token covers more than one cell. */
function multiCell(k: Token, model: WorkbookModel): boolean {
  if (k.kind !== "ref") return false;
  const t = k.target;
  if (k.prefix?.last != null) return true;
  switch (t.kind) {
    case "area":
      return t.a.row.n !== t.b.row.n || t.a.col.n !== t.b.col.n;
    case "rows":
    case "cols":
      return true;
    case "structured":
      return !/#this row|@/iu.test(t.body);
    case "name": {
      const d = model.names.find((n) => n.name.toLowerCase() === t.name.toLowerCase());
      const r = d?.refs[0];
      return (
        d !== undefined &&
        d.refs.length === 1 &&
        r !== undefined &&
        r.kind !== "cell" &&
        r.kind !== "name"
      );
    }
    case "cell":
    case "error":
      return false;
  }
}

/** The innermost call whose argument holds token i, with the argument's index; null at the formula's top. */
function placeOf(
  calls: readonly Call[],
  i: number,
): { readonly call: Call; readonly arg: number } | null {
  let best: { call: Call; arg: number } | null = null;
  for (const c of calls) {
    const arg = c.args.findIndex(([a, b]) => i >= a && i < b);
    if (arg < 0) continue;
    if (best === null || c.open > best.call.open) best = { call: c, arg };
  }
  return best;
}

/**
 * Functions whose arguments Excel evaluates as arrays, whatever sits inside them: a value-class argument nested in
 * one, ISNUMBER(range) inside SUMPRODUCT, takes the whole range. INDEX does so with its first, INDEX(ISBLANK(range),0).
 */
const ARRAY_CONTEXT: ReadonlySet<string> = new Set(["SUMPRODUCT", "MMULT", "MDETERM", "MINVERSE"]);

/**
 * A range or an array result where one value is taken: at the top, or in an argument of the value class. The calls
 * `one` names give one value, though their function may give an array.
 */
function intersected(t: Tokens, model: WorkbookModel, one: ReadonlySet<Token>): Token | null {
  const calls = callsOf(t.list);
  const takesOne = (i: number): boolean => {
    const arrayed = calls.some((c) => {
      const f = t.list[c.func];
      const name = f?.kind === "func" ? functionName(f.name) : "";
      const taken = ARRAY_CONTEXT.has(name) ? c.args : name === "INDEX" ? c.args.slice(0, 1) : [];
      return taken.some(([a, b]) => i >= a && i < b);
    });
    if (arrayed) return false;
    const p = placeOf(calls, i);
    if (p === null) return true;
    const f = t.list[p.call.func];
    const entry =
      f?.kind === "func" ? FUNCTION_CATALOG.functions.get(functionName(f.name)) : undefined;
    return entry !== undefined && argKind(entry, p.arg) === "value";
  };
  for (const [i, k] of t.list.entries()) {
    const array =
      k.kind === "func" &&
      !one.has(k) &&
      FUNCTION_CATALOG.functions.get(functionName(k.name))?.result === "array";
    if ((multiCell(k, model) || array) && takesOne(i)) return k;
  }
  return null;
}

/**
 * A colour rule's formula as it will be stored, no "=" before it, or the refusal. Excel works a rule's formula out as
 * an array one, so a range where one value is taken stands; a cell of another sheet, which the rules written here
 * cannot read, does not.
 */
export function checkTest(
  text: string,
  host: SheetModel,
  model: WorkbookModel,
  address: string,
): CheckedFormula {
  const bad = (position: number, problem: string): CheckedFormula => ({
    ok: false,
    reason: { code: "formula_invalid", at: address, formula: text, position, problem },
  });
  const first = tokenizeFormula(quoteSheets(text, model));
  if (!first.ok) return bad(first.at + 1, first.why);
  const t = tokenizeFormula(plainFunctions(first.tokens));
  if (!t.ok) return bad(t.at + 1, t.why);
  const table = t.tokens.list.find((k) => k.kind === "ref" && k.target.kind === "structured");
  if (table !== undefined) return bad(table.start + 1, "table_in_a_rule");
  const refused = refusedToken(t.tokens, model, host, address, NONE, () => null);
  if (refused !== null) return { ok: false, reason: refused };
  const wrong = argumentsWrong(t.tokens, address, text);
  if (wrong !== null) return { ok: false, reason: wrong };
  const away = t.tokens.list.find((k) => k.kind === "ref" && k.prefix !== null);
  if (away !== undefined) return bad(away.start + 1, "another_sheet");
  return { ok: true, stored: storedFormula(t.tokens.text), notes: [] };
}

/** A call with no range where one goes, or with more or fewer arguments than its function takes. */
function argumentsWrong(t: Tokens, at: string, formula: string): RefusalReason | null {
  const none = noRange(t);
  if (none !== null) {
    const [position, problem] = [none.start + 1, "no_range_for_a_test"];
    return { code: "formula_invalid", at, formula, position, problem, argument: none.argument };
  }
  const n = miscounted(t);
  if (n === null) return null;
  return { code: "formula_invalid", at, formula, position: n.start + 1, problem: "argument_count", count: n.count };
}

/**
 * The formula as it will be stored, with its repairs; or the refusal. `text` starts with "="; `coming` holds the tables
 * the same batch makes. `last`: the last row it is filled down to.
 */
export function checkFormula(
  text: string,
  at: CellAt,
  model: WorkbookModel,
  address: string,
  coming: TablesComing = NONE,
  last: number = at.row,
): CheckedFormula {
  const host = model.sheets.find((s) => s.key === at.sheet);
  if (host === undefined) throw new RangeError(`no sheet ${String(at.sheet)}`);
  const notes: SheetReceiptNote[] = [];
  const sent = text.slice(1).trim();
  const quoted = quoteSheets(sent, model);
  if (quoted !== sent) notes.push({ note: "sheet_quoted", field: address, from: sent, to: quoted });
  const first = tokenizeFormula(quoted);
  if (!first.ok)
    return {
      ok: false,
      reason: {
        code: "formula_invalid",
        at: address,
        formula: text,
        position: first.at + 1,
        problem: first.why,
      },
    };
  const upper = plainFunctions(first.tokens);
  if (upper !== quoted)
    notes.push({ note: "function_case", field: address, from: quoted, to: upper });
  const cased = tokenizeFormula(upper);
  const tables = new Tables(model, coming);
  const t = cased.ok ? tokenizeFormula(tables.spelled(cased.tokens, at)) : cased;
  if (!t.ok) throw new RangeError("a formula that tokenized stops tokenizing in upper case");
  const formula = `=${t.tokens.text}`;
  const past = pastLimit(t.tokens);
  if (past !== null)
    return {
      ok: false,
      reason: { code: "formula_invalid", at: address, formula, position: past.at + 1, problem: past.problem },
    };
  const refused = refusedToken(t.tokens, model, host, address, coming, (k) =>
    tables.refused(k, formula, at, last, address),
  );
  if (refused !== null) return { ok: false, reason: refused };
  const lookups = lookupsOf(t.tokens, model, at);
  const dynamic = t.tokens.list.find(
    (k) =>
      k.kind === "func" &&
      !lookups.calls.has(k) &&
      FUNCTION_CATALOG.arrayCapable.has(functionName(k.name)),
  );
  if (dynamic !== undefined)
    return {
      ok: false,
      reason: { code: "unsupported_in_v1", capability: "dynamic_array_write", anchor: null, at: address },
    };
  const many = (k: Token): boolean => multiCell(k, model);
  const invalid = (k: Token, problem: string): CheckedFormula => ({
    ok: false,
    reason: { code: "formula_invalid", at: address, formula, position: k.start + 1, problem },
  });
  if (lookups.refused !== null) return invalid(lookups.refused.at, lookups.refused.problem);
  const wrong = argumentsWrong(t.tokens, address, formula);
  if (wrong !== null) return { ok: false, reason: wrong };
  const one = intersected(t.tokens, model, lookups.calls) ?? reckonedRange(t.tokens, many);
  if (one !== null) return invalid(one, "implicit_intersection");
  const condition = conditionOverRange(t.tokens, many);
  if (condition !== null) return invalid(condition, "if_over_a_range");
  notes.push(...tableReferences(t.tokens, model, host, address));
  return { ok: true, stored: storedFormula(t.tokens.text), notes };
}
