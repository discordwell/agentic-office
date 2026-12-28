// What a formula's text says about whether the engine can be trusted with it: a reference into another workbook,
// something the engine lacks, or a feature where the engine and Excel disagree. The same rules judge a formula at
// open and a formula the agent writes later.
import { FUNCTION_CATALOG, type RiskyFeature } from "@agentic-office/contracts";
import type { SheetKey } from "@agentic-office/types";
import { soleToken } from "../formula/calls.ts";
import {
  callsOf,
  functionName,
  readFormula,
  tokenizeFormula,
  tooDeep,
  type FormulaRef,
  type Token,
  type Tokens,
} from "../formula/index.ts";
import { cellWith, formatCode, type CellModel, type FormulaInfo, type WorkbookModel } from "../sml/index.ts";
import { listAsOne } from "../sheet-ops/list-as-one.ts";
import { lookupWorkedOut, rangeFromIf, type Wide } from "./array-args.ts";
import { chooses, cutsOf, placed, writtenOver, type Cut, type FormCut } from "./branches.ts";
import { AMERICAN, writesApart, type Whose } from "./region.ts";
import { forgets, withLinked } from "./linked.ts";
import { spelled } from "./spelled-names.ts";
import { dateCode, workedOut } from "./text-round.ts";

/** What the formula says; a branch in `cuts` says nothing, as the engine is handed the formula without it. */
export interface FormulaFacts {
  readonly external: boolean;
  /** It reads a cell of another workbook that the file has no value for: empty to a formula Excel worked out. */
  readonly forgets: boolean;
  /** What the engine cannot compute here: a function it lacks, a data table, the 1904 date system. */
  readonly lacks: string | null;
  readonly risky: { readonly feature: RiskyFeature; readonly what: string } | null;
  /** NOW, TODAY, RAND or RANDBETWEEN: Excel computes them from its own clock. */
  readonly environment: boolean;
  /** The branches ao leaves for Excel in a formula it works out where it takes another. */
  readonly cuts: readonly Cut[];
  /** The functions it calls outside them. */
  readonly functions: readonly string[];
}
/** The cuts of the formulas of one R1C1 form, and the functions they call outside them. */
interface FormFacts {
  readonly cuts: readonly FormCut[];
  readonly functions: readonly string[];
}
/** What every formula of one workbook is judged against. */
export interface BookFacts {
  readonly model: WorkbookModel;
  readonly whose: Whose;
  /** The names that stand for a cell beside the one that uses them, in lower case. */
  readonly beside: ReadonlySet<string>;
  /** Names that reach another workbook, as "scope|name" in lower case; scope is "" for a workbook name. */
  readonly externalNames: ReadonlySet<string>;
  /** The facts of each formula cell asked for before. */
  readonly known: Map<CellModel, FormulaFacts>;
  /** The cuts in formulas of each R1C1 form on each sheet, read once a form. */
  readonly forms: Map<string, FormFacts>;
}

// IronCalc reads no workbookPr and computes every date in the 1900 system (its xlsx import, read at v0.9.1), so a
// function that turns serials into calendar dates or back is 1,462 days off in a 1904 workbook.
const DATE_SYSTEM = new Set([
  "DATE",
  "DATEVALUE",
  "DAY",
  "MONTH",
  "YEAR",
  "WEEKDAY",
  "WEEKNUM",
  "ISOWEEKNUM",
  "EDATE",
  "EOMONTH",
  "NETWORKDAYS",
  "NETWORKDAYS.INTL",
  "WORKDAY",
  "WORKDAY.INTL",
  "TODAY",
  "NOW",
  "DATEDIF",
  "DAYS360",
  "YEARFRAC",
  "TEXT",
  "VALUE",
  "NUMBERVALUE",
  "COUPDAYBS",
  "COUPDAYS",
  "COUPDAYSNC",
  "COUPNCD",
  "COUPNUM",
  "COUPPCD",
  "TBILLEQ",
  "TBILLPRICE",
  "TBILLYIELD",
]);
/** Their first argument, and the second where given, is a date serial; TEXT works out its early days (text-round.ts). */
const SERIAL_ARGS: ReadonlyMap<string, number> = new Map([
  ["DAY", 1],
  ["MONTH", 1],
  ["YEAR", 1],
  ["WEEKDAY", 1],
  ["WEEKNUM", 1],
  ["ISOWEEKNUM", 1],
  ["EDATE", 1],
  ["EOMONTH", 1],
  ["DATEDIF", 2],
  ["DAYS360", 2],
  ["YEARFRAC", 2],
  ["NETWORKDAYS", 2],
  ["WORKDAY", 1],
]);
/** Serial 61 is 1900-03-01: below it Excel counts a 29 February 1900 that never was. */
const FIRST_TRUE_SERIAL = 61;
const BUILTIN_CODES: ReadonlySet<string> = new Set(
  Array.from({ length: 50 }, (_, id) => formatCode(id, new Map()).toLowerCase()),
);

/**
 * Built-in codes IronCalc 0.9.1 shows otherwise than Excel: tenths of a second, 1 as 1.00E-00, and fractions, 1 1/2 as
 * "  /2".
 */
const UNLIKE: ReadonlySet<string> = new Set([
  "mm:ss",
  "mmss.0",
  "0.00e+00",
  "##0.0e+0",
  "# ?/?",
  "# ??/??",
]);

function nameKey(scope: SheetKey | null, name: string): string {
  return `${scope === null ? "" : String(scope)}|${name.toLowerCase()}`;
}

export function bookFacts(model: WorkbookModel, whose: Whose = AMERICAN): BookFacts {
  const external = new Set<string>();
  let grew = true;
  while (grew) {
    grew = false;
    for (const n of model.names) {
      const key = nameKey(n.scope, n.name);
      if (external.has(key)) continue;
      const reaches = n.refs.some(
        (r) =>
          r.kind === "external" ||
          (r.kind === "name" &&
            (external.has(nameKey(n.scope, r.name)) || external.has(nameKey(null, r.name)))),
      );
      if (reaches) {
        external.add(key);
        grew = true;
      }
    }
  }
  return { model, whose, beside: namesBeside(model), externalNames: external, known: new Map(), forms: new Map() };
}

function isExternal(f: FormulaInfo, c: CellModel, book: BookFacts): boolean {
  return f.refs.some(
    (r) =>
      r.kind === "external" ||
      (r.kind === "name" &&
        (book.externalNames.has(nameKey(r.sheet ?? c.at.sheet, r.name)) ||
          book.externalNames.has(nameKey(null, r.name)))),
  );
}

export const DEEP = "the formula has too many parts one inside the other for ao to work out";

/** Whether a formula is so deep that it would stop the engine for the whole workbook; no short one is. */
export function deepFormula(stored: string): boolean {
  if (stored.length < 200) return false;
  const t = tokenizeFormula(stored);
  return t.ok && tooDeep(t.tokens);
}

/** A table a formula names that the workbook lacks, or a column its table does; null when it has them all. */
function noTable(f: FormulaInfo, model: WorkbookModel): string | null {
  for (const r of f.refs) {
    if (r.kind !== "structured" || r.table === null) continue;
    const name = r.table.toLowerCase();
    const table = model.sheets.flatMap((s) => s.tables).find((t) => t.name.toLowerCase() === name);
    if (table === undefined) return `the workbook has no table ${r.table} yet`;
    const has = (column: string | null): boolean =>
      column === null || table.columns.some((c) => c.name.toLowerCase() === column.toLowerCase());
    const lacked = [r.column, r.toColumn].find((c) => !has(c));
    if (lacked != null) return `the table ${table.name} has no column ${lacked} yet`;
  }
  return null;
}

/** Functions the engine lacks and is handed in the terms of others (aggregate-engine.ts). */
const HANDED: ReadonlySet<string> = new Set(["AGGREGATE"]);

function lacksOf(f: FormulaInfo, model: WorkbookModel): string | null {
  if (f.storage === "data_table") return "IronCalc computes no data table";
  if (f.stored === "") return "the formula's text could not be read";
  if (deepFormula(f.stored)) return DEEP;
  for (const name of f.functions) {
    const entry = FUNCTION_CATALOG.functions.get(name);
    if (entry === undefined || (!entry.engine && !HANDED.has(name))) return `IronCalc lacks ${name}`;
  }
  if (f.beyond?.nested === true) return "one of its ranges ends in what an IF gives, or in another range";
  if (model.date1904 && f.functions.some((n) => DATE_SYSTEM.has(n)))
    return "IronCalc computes dates only in the 1900 date system, and this workbook uses 1904";
  return null;
}

const text = (t: Tokens, i: number | null): string => {
  const tok = i === null ? undefined : t.list[i];
  return tok === undefined ? "" : t.text.slice(tok.start, tok.end);
};
const kind = (t: Tokens, i: number | null): Token["kind"] | null =>
  i === null ? null : (t.list[i]?.kind ?? null);

/**
 * What a TEXT call's code makes risky, or null: a code TEXT stores no value for is named, with a form that stores.
 */
function textFormat(t: Tokens, range: readonly [number, number] | undefined): string | null {
  const i = range === undefined ? null : soleToken(t.list, range);
  if (kind(t, i) !== "string") return "TEXT with a custom format code";
  const code = text(t, i).slice(1, -1).replaceAll('""', '"');
  const lc = code.toLowerCase();
  if ((BUILTIN_CODES.has(lc) && !UNLIKE.has(lc)) || workedOut(code) || dateCode(code)) return null;
  if (/[hs]/iu.test(bare(code)))
    return `TEXT with the time code "${code}", which ao does not work out: write h, hh, m, mm, s, ss, [h] or AM/PM, with a date's parts where wanted, between colons, spaces, points or dashes, as "hh:mm", "[h]:mm", "h:mm AM/PM" or "d mmm yyyy hh:mm"`;
  if (dateLike(code))
    return `TEXT with the date code "${code}", which ao does not work out: write the date's parts alone, d to dddd, m to mmmm and yy or yyyy, between spaces, slashes, dashes, points or commas, as "d mmmm yyyy", "dd/mm/yyyy" or "mmm yy"`;
  return `TEXT with the format code "${code}", which ao does not work out: write a code of zeros, as "00", "0.00" or "0%", or of #,##0, as "#,##0.00", alone or with words or a currency sign around it, as "$#,##0.00", or DOLLAR(value, 2)`;
}

/** A code without its quoted words, its escaped characters, and its brackets but those of hours or seconds past 24. */
const bare = (code: string): string => code.replace(/"[^"]*"|\\.|\[(?!h+\]|s+\])[^\]]*\]/giu, "");

/** A code that shows a date: a day, a month or a year. A time's code is told apart before. */
const dateLike = (code: string): boolean => /[dmy]/iu.test(bare(code));

function earlySerial(t: Tokens, range: readonly [number, number] | undefined): boolean {
  if (range === undefined) return false;
  const i = soleToken(t.list, range);
  return kind(t, i) === "number" && Number(text(t, i)) < FIRST_TRUE_SERIAL;
}

/** A reference a defined name holds that reaches more than one cell, or may: anything but one cell or another book. */
const manyRef = (r: FormulaRef): boolean =>
  r.kind === "range"
    ? r.range.top !== r.range.bottom || r.range.left !== r.range.right
    : r.kind !== "cell" && r.kind !== "external";

/** A table of the workbook, or a defined name that holds a range, by its name in any case. */
export const wideOf =
  (model: WorkbookModel): Wide =>
  (name) => {
    const n = name.toLowerCase();
    const table = model.sheets.some((s) => s.tables.some((t) => t.name.toLowerCase() === n));
    return table || model.names.some((d) => d.name.toLowerCase() === n && d.refs.some(manyRef));
  };

/** What a call makes risky; an array formula's IF that gives a range is looked at with its text (engine-formula.ts). */
function callFeature(t: Tokens, { model, whose }: BookFacts, array: boolean): FormulaFacts["risky"] {
  const calls = callsOf(t.list);
  const wide = wideOf(model);
  const one = (array ? null : rangeFromIf(t, calls, wide)) ?? lookupWorkedOut(t, calls, array);
  if (one !== null) return one;
  for (const call of calls) {
    const tok = t.list[call.func];
    const name = tok?.kind === "func" ? functionName(tok.name) : "";
    // Another country's code is written out by its own letters and signs (said-sites.ts).
    const code = name === "TEXT" && !writesApart(whose.region) ? textFormat(t, call.args[1]) : null;
    if (code !== null) return { feature: "text_custom_format", what: code };
    if (name === "DATE") {
      const year = soleToken(t.list, call.args[0] ?? [0, 0]);
      const month = soleToken(t.list, call.args[1] ?? [0, 0]);
      const y = kind(t, year) === "number" ? Number(text(t, year)) : null;
      const m = kind(t, month) === "number" ? Number(text(t, month)) : null;
      if ((y === 0 || y === 1900) && m !== null && m <= 2)
        return { feature: "date_before_1900_03_01", what: "a date before 1900-03-01" };
    }
    const serials = SERIAL_ARGS.get(name) ?? 0;
    for (let a = 0; a < serials; a++)
      if (earlySerial(t, call.args[a]))
        return { feature: "date_before_1900_03_01", what: "a date before 1900-03-01" };
  }
  return null;
}

/**
 * The union operator (a comma inside parentheses that are not a call's, nor in a list in braces) or the intersection
 * operator (a space).
 */
function operators(t: Tokens): boolean {
  const stack: boolean[] = [];
  const list = t.list;
  const near = (from: number, step: 1 | -1): Token | undefined => {
    for (let i = from; i >= 0 && i < list.length; i += step)
      if (list[i]?.kind !== "space") return list[i];
    return undefined;
  };
  for (let i = 0; i < list.length; i++) {
    const tok = list[i];
    if (tok === undefined) continue;
    if (tok.kind === "open") stack.push(list[i - 1]?.kind === "func");
    else if (tok.kind === "brace_open") stack.push(true);
    else if (tok.kind === "close" || tok.kind === "brace_close") stack.pop();
    else if (tok.kind === "comma" && stack.length > 0 && stack.at(-1) === false) return true;
    else if (tok.kind === "space") {
      const before = near(i - 1, -1);
      const after = near(i + 1, 1);
      const left = before?.kind === "ref" || before?.kind === "close";
      const right = after?.kind === "ref" || after?.kind === "open" || after?.kind === "func";
      if (left && right) return true;
    }
  }
  return false;
}

// Only a formula whose text could hold one of these is tokenized: most formulas are plain arithmetic.
const MAY_HOLD = /TEXT|DATE|DAY|MONTH|YEAR|WEEK|DAYS360|YEARFRAC|WORKDAY|SUMPRODUCT|\[|[ ,]/iu;

function riskyOf(f: FormulaInfo, book: BookFacts): FormulaFacts["risky"] {
  if (!book.model.calc.fullPrecision)
    return {
      feature: "precision_as_displayed",
      what: "a workbook that calculates with values as displayed",
    };
  if (f.refs.some((r) => r.kind === "three_d"))
    return { feature: "three_d_reference", what: "a reference across sheets" };
  if (f.functions.includes("CELL") || f.functions.includes("INFO"))
    return { feature: "environment_function", what: "CELL or INFO, which describe Excel itself" };
  if (!MAY_HOLD.test(f.stored)) return null;
  const tokenized = tokenizeFormula(f.stored);
  if (!tokenized.ok) return null;
  const t = tokenized.tokens;
  const call = callFeature(t, book, f.spill !== null);
  if (call !== null) return call;
  if (operators(t))
    return { feature: "union_or_intersection", what: "the union or intersection operator" };
  return null;
}

const AS_ONE =
  "a range stands where a plain formula takes one value, so Excel reads one cell of it or gives #VALUE!: SUMPRODUCT takes a range whole, as =SUMPRODUCT(LEN(A2:A9)), and a formula typed in an empty cell is entered as an array formula where it needs that";
/** The engine works such a formula out over the whole range, but inside SUMPRODUCT, of which it tells itself. */
const takesOne = (c: CellModel, f: FormulaInfo): boolean => !f.functions.includes("SUMPRODUCT") && listAsOne(cellWith(c, { formula: f })) !== null;

/** Why a name leaves a formula for Excel: it stands for a cell beside the one that uses it, which the engine takes for one place. */
function besideOf(f: FormulaInfo, { at }: CellModel, { model, beside }: BookFacts): string | null {
  if (beside.size === 0 || (at.row === 1 && at.col === 1)) return null;
  const name = f.refs.find((r) => r.kind === "name" && beside.has(r.name.toLowerCase()));
  return name?.kind !== "name" ? null : `the name ${name.name} stands for a cell beside the one that uses it (${model.names.find((n) => n.name.toLowerCase() === name.name.toLowerCase())?.formula ?? ""})`;
}

/** The names, in lower case, whose formula is of cells beside the one that uses them, or that hold such a name. */
function namesBeside(model: WorkbookModel): ReadonlySet<string> {
  const out = new Set<string>();
  for (let grew = true; grew; ) {
    grew = false;
    for (const n of model.names) {
      const key = n.name.toLowerCase();
      const is = n.refs.some((r) => ((r.kind === "cell" || r.kind === "range") && r.absolute.includes(false)) || (r.kind === "name" && out.has(r.name.toLowerCase())));
      if (n.builtin !== null || out.has(key) || !is) continue;
      out.add(key);
      grew = true;
    }
  }
  return out;
}

/** What in a formula of the sheet leaves it for Excel, by its text and the book's settings. */
function leftBy(f: FormulaInfo, c: CellModel, book: BookFacts): Pick<FormulaFacts, "external" | "lacks" | "risky"> {
  const external = isExternal(f, c, book);
  const lacks = external ? null : (lacksOf(f, book.model) ?? (takesOne(c, f) ? AS_ONE : null) ?? besideOf(f, c, book));
  const risky = external || lacks !== null ? null : riskyOf(f, book);
  return { external, lacks: external || risky !== null ? lacks : (lacks ?? noTable(f, book.model)), risky };
}

/** Formulas of several values, each of which may take another branch. */
const ONE_BY_ONE: ReadonlySet<FormulaInfo["storage"]> = new Set(["array", "dynamic_array", "data_table"]);

/** The branches without which the formulas of one form leave nothing for Excel, or none. */
function formFacts(f: FormulaInfo, c: CellModel, book: BookFacts): FormFacts {
  const none = { cuts: [], functions: f.functions };
  if (ONE_BY_ONE.has(f.storage) || !chooses(f.functions)) return none;
  const form = `${c.at.sheet}|${f.relative}`;
  const known = book.forms.get(form);
  if (known !== undefined) return known;
  const sheets = withLinked(book.model);
  const cuts = cutsOf(f.stored, (text) => {
    const part = leftBy({ ...f, ...readFormula(text, sheets), stored: text }, c, book);
    if (part.external) return "its value comes from another workbook";
    return part.lacks ?? (part.risky === null ? null : `it uses ${part.risky.what}`);
  });
  const rest = cuts === null ? null : readFormula(writtenOver(f.stored, placed(f.stored, cuts)), sheets);
  const facts = cuts === null || rest === null ? none : { cuts, functions: rest.functions };
  book.forms.set(form, facts);
  return facts;
}

export function formulaFacts(given: CellModel, book: BookFacts): FormulaFacts | null {
  const c = spelled(given, book.model);
  const f = c.formula;
  if (f === null) return null;
  const known = book.known.get(c);
  if (known !== undefined) return known;
  const environment = f.functions.some(
    (n) =>
      FUNCTION_CATALOG.functions.get(n)?.volatile === "environment" && n !== "CELL" && n !== "INFO",
  );
  const left = leftBy(f, c, book);
  const form = left.lacks === null && left.risky === null ? null : formFacts(f, c, book);
  const cuts = placed(f.stored, form?.cuts ?? []);
  const facts = {
    ...(cuts.length === 0 ? left : { external: false, lacks: null, risky: null }),
    forgets: book.model.links.length > 0 && forgets(book.model, given.formula?.stored ?? ""),
    environment,
    cuts,
    functions: form?.functions ?? f.functions,
  };
  book.known.set(c, facts);
  return facts;
}
