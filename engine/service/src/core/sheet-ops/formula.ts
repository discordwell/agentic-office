// A formula an operation writes: it must parse, call only functions Excel has, and name only names and sheets the
// workbook has. A range where a plain formula takes one value, SUM(B2:B9*C2:C9) or SUMPRODUCT(IFERROR(B2:B9,0)), and a
// dynamic-array function, COUNTA(UNIQUE(A2:A9)), make an array formula where the whole gives one value (taken-as-one.ts,
// one-value.ts), because a plain one is legacy to Excel, which reads one row's cell there; one of several values is
// refused. A lookup of one value is a plain formula (lookup-shape.ts). Function names in lower case or with the file's prefix, and unquoted sheet names with
// spaces, are repaired.
import { FUNCTION_CATALOG, type RefusalReason, type SheetReceiptNote } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import { byNearness } from "../constructs/bookmarks.ts";
import {
  functionName,
  misplaced,
  printWith,
  refText,
  storedFormula,
  tokenizeFormula,
  type Token,
  type Tokenized,
  type Tokens,
} from "../formula/index.ts";
import { fileName, linkNumber, remembers } from "../calc/linked.ts";
import type { DefinedName, SheetModel, WorkbookModel } from "../sml/index.ts";
import { miscounted } from "./argument-counts.ts";
import { pastLimit } from "./formula-limits.ts";
import { lookupsOf } from "./lookup-shape.ts";
import { fillsSeveral, givesOneValue, wholeLineGiven } from "./one-value.ts";
import { Tables, type TablesComing } from "./own-table.ts";
import { tableReferences } from "./table-refs.ts";
import { takenAsOne } from "./taken-as-one.ts";
import { noRange } from "./tested-ranges.ts";

export type CheckedFormula =
  | {
      readonly ok: true;
      readonly stored: string;
      /** Whether Excel gives its value only where it is entered as an array formula, over its one cell. */
      readonly array: boolean;
      /** Whether its answer fills several cells; "maybe" where only the values it reads tell. */
      readonly spills: boolean | "maybe";
      readonly notes: readonly SheetReceiptNote[];
    }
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

/** The formula's tokens, or where and why Excel reads none: a sign it has no place for, or a value or operator missing. */
function readAs(text: string): Tokenized {
  const t = tokenizeFormula(text);
  const off = t.ok ? misplaced(t.tokens) : null;
  return off === null ? t : { ok: false, ...off };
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

/** The first call of a function that gives a list, FILTER or UNIQUE, but a lookup of one value, one of `single`. */
const spillingCall = (t: Tokens, single: ReadonlySet<Token>): Token | null =>
  t.list.find((k) => k.kind === "func" && !single.has(k) && FUNCTION_CATALOG.arrayCapable.has(functionName(k.name))) ?? null;

/** The formula with each other workbook by its link's number, which it may name by its file: [Rates.xlsx]Rates!B2. */
function numbered(t: Tokens, model: WorkbookModel): Tokens {
  const text = printWith(t, (k) => {
    const n = k.prefix?.book == null ? null : linkNumber(model, k.prefix.book);
    return k.prefix === null || n === null || k.prefix.book === `[${n}]` ? null : refText({ ...k.prefix, book: `[${n}]` }, k.target);
  });
  const again = text === t.text ? null : tokenizeFormula(text);
  return again?.ok === true ? again.tokens : t;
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
    if (k.prefix?.book != null) {
      const known = linkNumber(model, k.prefix.book) !== null;
      if (known && remembers(model, k.prefix, k.target)) continue;
      const links = model.links.flatMap((l) => (l.target === null ? [] : [fileName(l.target)]));
      return { code: "link_unknown", at, reads: t.text.slice(k.start, k.end), why: known ? "no_value" : "no_link", links };
    }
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

/** Whether a name's own formula, which is more than a reference, gives several values: `deep`: names within names. */
function givesSeveral(name: DefinedName, model: WorkbookModel, deep: number): boolean {
  const read = tokenizeFormula(name.formula);
  const [sheet] = model.sheets;
  if (!read.ok || sheet === undefined || deep > 8) return false;
  const at = { sheet: name.scope ?? sheet.key, row: 1, col: 1 };
  const many = (k: Token): boolean => multiCell(k, model, deep + 1);
  return takenAsOne(read.tokens, many, lookupsOf(read.tokens, model, at).calls) !== null && !givesOneValue(read.tokens, model, at, many);
}

/** Whether a reference token covers more than one cell. */
function multiCell(k: Token, model: WorkbookModel, deep = 0): boolean {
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
      if (d === undefined) return false;
      if (d.refs.length !== 1 || r === undefined || r.span[0] !== 0 || r.span[1] !== d.formula.length) return givesSeveral(d, model, deep);
      return r.kind !== "cell" && r.kind !== "name";
    }
    case "cell":
    case "error":
      return false;
  }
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
  const first = readAs(quoteSheets(text, model));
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
  return { ok: true, stored: storedFormula(t.tokens.text), array: false, spills: false, notes: [] };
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

/** Functions Excel works out though its pages list none of them: a file that calls one is no file with an error. */
const UNLISTED: ReadonlySet<string> = new Set(
  "COPILOT DATESTRING FIELDVALUE ISTHAIDIGIT NUMBERSTRING PY ROUNDBAHTDOWN ROUNDBAHTUP SQL.REQUEST THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING THAIYEAR USDOLLAR".split(" "),
);

/**
 * What keeps the text a file holds from being a formula: a sign with no place, arguments too few or too many, a sheet's
 * name with a space and no quotes. Or each function, name and sheet in it that neither Excel nor the workbook has. Empty
 * for a formula with none of these, whatever ao itself would make of it, and for one stored with its equals sign, which
 * Excel reads.
 */
export function unreadBy(held: string, host: SheetModel, model: WorkbookModel): RefusalReason[] {
  const stored = held.replace(/^=/u, "");
  const [at, formula] = ["", `=${stored}`];
  const bad = (position: number, problem: string): RefusalReason[] => [{ code: "formula_invalid", at, formula, position, problem }];
  const read = readAs(stored);
  if (!read.ok) return bad(read.at + 1, read.why);
  const { list } = read.tokens;
  const isAway = (k: Token): boolean => k.kind === "ref" && k.prefix !== null && k.prefix.book === null && k.prefix.first !== null && sheetOf(model, k.prefix.first) === undefined;
  const stray = list.find(isAway);
  if (stray !== undefined && quoteSheets(stored, model) !== stored) return bad(stray.start + 1, "a sheet's name with a space and no quotes");
  const wrong = argumentsWrong(read.tokens, at, formula);
  if (wrong !== null) return [wrong];
  const own = new Set(model.names.map((n) => n.name.toUpperCase()));
  const known = (k: Token): boolean =>
    k.kind === "func" ? own.has(functionName(k.name)) || UNLISTED.has(functionName(k.name)) || k.name.startsWith("_") : k.kind === "ref" && k.prefix !== null && k.prefix.book !== null;
  const binds = list.filter((k) => k.kind === "func" && BINDERS.has(functionName(k.name)));
  return list.flatMap((k) => (known(k) ? [] : (refusedToken({ ...read.tokens, list: [...binds, k] }, model, host, at, NONE, () => null) ?? [])));
}

/** Where a comma stands that is in no function's brackets, a union's or a list's, 2,5 in =A1*2,5; null for none. */
function bareComma({ list }: Tokens): number | null {
  let depth = 0;
  for (const t of list) {
    if (t.kind === "open" || t.kind === "brace_open") depth++;
    else if (t.kind === "close" || t.kind === "brace_close") depth--;
    else if (t.kind === "comma" && depth === 0) return t.start;
  }
  return null;
}

/**
 * The formula as it will be stored, with its repairs; or the refusal. `text` starts with "="; `coming` holds the tables
 * the same batch makes. `last`: the last row it is filled down to. `maySpill`: its answer may fill several cells.
 */
export function checkFormula(
  text: string,
  at: CellAt,
  model: WorkbookModel,
  address: string,
  coming: TablesComing = NONE,
  last: number = at.row,
  maySpill = false,
): CheckedFormula {
  const host = model.sheets.find((s) => s.key === at.sheet);
  if (host === undefined) throw new RangeError(`no sheet ${String(at.sheet)}`);
  const notes: SheetReceiptNote[] = [];
  const sent = text.slice(1).trim();
  const quoted = quoteSheets(sent, model);
  if (quoted !== sent) notes.push({ note: "sheet_quoted", field: address, from: sent, to: quoted });
  const first = readAs(quoted);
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
  // Another workbook goes by its link's number in the file, whichever way it is named here.
  const read = numbered(first.tokens, model);
  const comma = bareComma(read);
  if (comma !== null)
    return {
      ok: false,
      reason: { code: "formula_invalid", at: address, formula: text, position: comma + 1, problem: "a comma stands outside every bracket, where Excel takes none: a number's decimals follow a point, as 2.5" },
    };
  const upper = plainFunctions(read);
  if (upper !== read.text)
    notes.push({ note: "function_case", field: address, from: read.text, to: upper });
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
  const many = (k: Token): boolean => multiCell(k, model);
  const invalid = (k: Token, problem: string): CheckedFormula => ({
    ok: false,
    reason: { code: "formula_invalid", at: address, formula, position: k.start + 1, problem },
  });
  if (lookups.refused !== null && !(maySpill && ["lookup_of_several_values", "lookup_gives_several_cells"].includes(lookups.refused.problem))) return invalid(lookups.refused.at, lookups.refused.problem);
  const wrong = argumentsWrong(t.tokens, address, formula);
  if (wrong !== null) return { ok: false, reason: wrong };
  const range = takenAsOne(t.tokens, many, lookups.calls);
  const spills = spillingCall(t.tokens, lookups.calls);
  const array = range !== null || spills !== null || lookups.array;
  if (maySpill) {
    const spills = fillsSeveral(t.tokens, model, at);
    const line = spills === false ? null : wholeLineGiven(t.tokens);
    if (line !== null) return invalid(line, "fills_whole_lines");
    notes.push(...tableReferences(t.tokens, model, host, address));
    return { ok: true, stored: storedFormula(t.tokens.text), array, spills, notes };
  }
  if (array && !givesOneValue(t.tokens, model, at, many)) {
    if (range !== null && spills === null) return invalid(range, "implicit_intersection");
    return { ok: false, reason: { code: "unsupported_in_v1", capability: "dynamic_array_write", anchor: null, at: address } };
  }
  notes.push(...tableReferences(t.tokens, model, host, address));
  return { ok: true, stored: storedFormula(t.tokens.text), array, spills: false, notes };
}
