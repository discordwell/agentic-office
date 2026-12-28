// A data validation as a read shows it and a write checks it (ECMA-376 Part 1): a list's values, from its own text or
// from the cells its range or name reads, and the bounds of a number, a date, a time or a text's length. A custom
// formula, or a bound that reads a cell, is shown as written and never checked.
import type { SheetView } from "@agentic-office/contracts";
import { formatA1, type Area, type CellAt, type SheetKey } from "@agentic-office/types";
import { readFormula, translateFormula, type FormulaRef, type SheetNames } from "../formula/index.ts";
import type { CellModel, SheetModel, Validation, WorkbookModel } from "../sml/model.ts";
import { renderNumber } from "../sml/numfmt.ts";
import { valueOf } from "./grid.ts";
import { shownText } from "./shown.ts";

/** Values a list's line shows before "and N more". */
const LIST_SHOWN = 30;

const OPERATORS: Readonly<Record<string, string>> = {
  between: "between",
  notBetween: "not between",
  equal: "equal to",
  notEqual: "not equal to",
  greaterThan: "greater than",
  lessThan: "less than",
  greaterThanOrEqual: "at least",
  lessThanOrEqual: "at most",
};
const TYPES: Readonly<Record<string, string>> = {
  whole: "whole number",
  decimal: "number",
  date: "date",
  time: "time",
  textLength: "text length",
};

export function sheetNames(model: WorkbookModel): SheetNames {
  const keys = new Map(model.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  return { key: (name) => keys.get(name.toLowerCase()) ?? null };
}

type Range = { readonly sheet: SheetKey | null; readonly range: Area };

/** "A2#": all that the formula of A2 spills. */
const SPILLED = /^\s*_xlfn\.ANCHORARRAY\(/iu;

/**
 * The one range a list's formula reads, through a name when it names one. Null where a function works it out:
 * "INDIRECT(B2)" reads the list that B2 names, and not B2.
 */
export function listRange(model: WorkbookModel, host: SheetModel, formula: string): Range | null {
  const names = sheetNames(model);
  const sole = (f: string): FormulaRef | null => {
    const { refs, functions } = readFormula(f, names);
    return refs.length === 1 && functions.length === 0 ? (refs[0] ?? null) : null;
  };
  let [ref, by] = [sole(formula), formula];
  if (ref?.kind === "name") {
    const want = ref.name.toLowerCase();
    by = model.names.find((x) => x.name.toLowerCase() === want && (x.scope === null || x.scope === host.key))?.formula ?? "";
    ref = sole(by);
  }
  if (ref?.kind !== "cell" && ref?.kind !== "range") return null;
  if (!SPILLED.test(by)) return ref;
  const { sheet: key, range } = ref;
  const sheet = key === null ? host : model.sheets.find((s) => s.key === key);
  const spill = sheet?.cells.get(range.top, range.left)?.formula?.spill ?? null;
  return spill === null ? null : { sheet: key, range: spill };
}

interface Entry {
  readonly text: string;
  readonly n: number | null;
}

/** A list's entries: its own text, or what the cells it reads hold, blanks left out; null when neither reads. */
function entries(model: WorkbookModel, host: SheetModel, v: Validation): Entry[] | null {
  if (v.listValues !== null) return v.listValues.map((text) => ({ text, n: null }));
  return cellsRead(model, host, v)?.map((c) => {
    const value = valueOf(c);
    return { text: shownText(c, model).shown, n: value?.kind === "number" ? value.n : null };
  }) ?? null;
}

/** The cells a list's range or name reads, those that show nothing left out; null when it does not read, or one holds a formula with no value. */
function cellsRead(model: WorkbookModel, host: SheetModel, v: Validation): CellModel[] | null {
  const r = listRange(model, host, v.formula1);
  const sheet = r?.sheet == null ? host : model.sheets.find((s) => s.key === r.sheet);
  if (r === null || sheet === undefined) return null;
  const out: CellModel[] = [];
  for (let row = r.range.top; row <= r.range.bottom; row++)
    for (let col = r.range.left; col <= r.range.right; col++) {
      const c = sheet.cells.get(row, col);
      if (c?.formula != null && c.cached === null) return null;
      if (c !== undefined && shownText(c, model).shown !== "") out.push(c);
    }
  return out;
}

/** The cells a list reads its choices from; none for one whose choices are typed or do not read. */
export const listCells = (model: WorkbookModel, host: SheetModel, v: Validation): CellModel[] =>
  v.listValues === null ? (cellsRead(model, host, v) ?? []) : [];

/** A bound as a person reads it: a date's serial as its date, a time's fraction as its time, else as written. */
function boundText(model: WorkbookModel, type: Validation["type"], f: string): string {
  const n = Number(f);
  if (f === "" || !Number.isFinite(n) || (type !== "date" && type !== "time")) return f;
  const r = renderNumber(
    { kind: "number", n },
    type === "date" ? "yyyy-mm-dd" : "hh:mm",
    model.date1904,
  );
  return "shown" in r ? r.shown : f;
}

/** "list: Venue hire, Travel", "list from Lists!$A$2:$A$9: Venue hire,...", "whole number between 0 and 10". */
export function ruleText(model: WorkbookModel, host: SheetModel, v: Validation): string {
  if (v.type === "list") {
    const list = entries(model, host, v);
    const head = v.listValues === null ? `list from ${v.formula1}` : "list";
    if (list === null) return head;
    const more = list.length > LIST_SHOWN ? ` and ${list.length - LIST_SHOWN} more` : "";
    return `${head}: ${list
      .slice(0, LIST_SHOWN)
      .map((e) => e.text)
      .join(", ")}${more}`;
  }
  if (v.type === "custom") return `custom =${v.formula1}`;
  const op = v.operator ?? "between";
  const a = boundText(model, v.type, v.formula1);
  const b = v.formula2 === null ? "" : boundText(model, v.type, v.formula2);
  const bounds = op === "between" || op === "notBetween" ? `${a} and ${b}` : a;
  return `${TYPES[v.type] ?? v.type} ${OPERATORS[op] ?? op} ${bounds}`;
}

/** The validation's areas as a read names them: "A23:A37 G48:G51". */
export const areasText = (v: Validation): string => v.at.map((a) => formatA1(a, null)).join(" ");

/** The sheet's validations as a read lists them, in file order, less a rule that only shows a message; the key is
 * left out when there is none, so a read of a sheet with none is as it was. */
export function validationsOf(
  model: WorkbookModel,
  sheet: SheetModel,
): Pick<SheetView, "validations"> {
  const lines = sheet.validations
    .filter((v) => v.type !== "any")
    .map((v) => ({ at: areasText(v), rule: ruleText(model, sheet, v) }));
  return lines.length === 0 ? {} : { validations: lines };
}

/** The first validation on the cell, as the file lists them, or null. */
export function validationAt(sheet: SheetModel, row: number, col: number): Validation | null {
  return (
    sheet.validations.find((v) =>
      v.at.some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right),
    ) ?? null
  );
}

export type Sent =
  | { readonly kind: "number"; readonly n: number }
  | { readonly kind: "text"; readonly s: string }
  | { readonly kind: "bool"; readonly b: boolean };

function inBounds(op: string, n: number, a: number, b: number | null): boolean {
  const lo = b === null ? a : Math.min(a, b);
  const hi = b === null ? a : Math.max(a, b);
  switch (op) {
    case "notBetween":
      return n < lo || n > hi;
    case "equal":
      return n === a;
    case "notEqual":
      return n !== a;
    case "greaterThan":
      return n > a;
    case "lessThan":
      return n < a;
    case "greaterThanOrEqual":
      return n >= a;
    case "lessThanOrEqual":
      return n <= a;
    default:
      return n >= lo && n <= hi;
  }
}

/** A list takes the value when an entry reads the same, case-blind and trimmed, or holds the same number. */
function onList(list: readonly Entry[], value: Sent): boolean {
  const text =
    value.kind === "text" ? value.s : value.kind === "bool" ? String(value.b) : String(value.n);
  const want = text.trim().toLowerCase();
  return list.some(
    (e) => e.text.trim().toLowerCase() === want || (value.kind === "number" && e.n === value.n),
  );
}

/** A bound of a validation at one of its cells: a number, or what the one cell that its formula reads holds there; null where it cannot be told here. */
function boundAt(model: WorkbookModel, host: SheetModel, v: Validation, formula: string, at: CellAt | undefined): number | null {
  const n = formula.trim() === "" ? Number.NaN : Number(formula);
  if (Number.isFinite(n)) return n;
  const [first] = v.at;
  const here = at === undefined || first === undefined ? formula : (translateFormula(formula, { row: first.top, col: first.left }, at)?.text ?? formula);
  const { refs, functions } = readFormula(here, sheetNames(model));
  const [ref, more] = refs;
  if (ref?.kind !== "cell" || more !== undefined || functions.length > 0 || !/^[^-+*/^&=<>%"()]+$/u.test(here)) return null;
  const sheet = ref.sheet === null ? host : model.sheets.find((s) => s.key === ref.sheet);
  const c = sheet?.cells.get(ref.range.top, ref.range.left);
  const held = c === undefined ? null : valueOf(c);
  return held?.kind === "number" ? held.n : null;
}

/** Whether the validation takes a constant written by a tool: false where Excel's check refuses it, null where it
 * cannot be told here (a custom formula, a bound that a formula works out, a list from a range that does not read).
 * `at`: the cell, from which a bound in another cell is found. */
export function takes(
  model: WorkbookModel,
  host: SheetModel,
  v: Validation,
  value: Sent,
  at?: CellAt,
): boolean | null {
  if (v.type === "any" || v.type === "custom") return null;
  if (v.type === "list") {
    const list = entries(model, host, v);
    return list === null ? null : onList(list, value);
  }
  const a = boundAt(model, host, v, v.formula1, at);
  const b = v.formula2 === null ? null : boundAt(model, host, v, v.formula2, at);
  if (a === null || (v.formula2 !== null && b === null)) return null;
  const op = v.operator ?? "between";
  if (v.type === "textLength") return value.kind === "bool" ? null : inBounds(op, value.kind === "text" ? value.s.length : String(value.n).length, a, b);
  if (value.kind !== "number") return false;
  if (v.type === "whole" && !Number.isInteger(value.n)) return false;
  return inBounds(op, value.n, a, b);
}
