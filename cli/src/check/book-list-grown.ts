// Entries put right under the cells that a drop-down list reads its choices from, whose range ends above them: the list
// on the sheet has the new entry, and nobody can choose it.
import { isTotal, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, listRange, shownText } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { listed, placesOf } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The most letters of an entry; what is longer under a list is a note about it. */
const ENTRY = 40;
/** Entries, and places of the lists, named one by one; past this many they are counted. */
const NAMED = 3;

/** A drop-down list whose choices went on under the cells it reads. */
export interface Grown {
  readonly host: SheetModel;
  readonly rule: Validation;
  readonly sheet: SheetModel;
  /** What it reads. */
  readonly reads: Area;
  readonly entries: readonly CellModel[];
}

const shownIn = (model: WorkbookModel, c: CellModel): string => shownText(c, model).shown.trim();
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** An entry like those of the list above it: typed, of their kind, and no sentence. */
const isEntry = (c: CellModel | undefined, kind: CellModel["input"]["kind"]): c is CellModel =>
  c !== undefined && isFilled(c) && c.formula === null && c.input.kind === kind && (c.input.kind !== "text" || (c.input.s.length <= ENTRY && !/[.:]\s*$/u.test(c.input.s)));

const wordsIn = (c: CellModel | undefined): number => (c?.input.kind === "text" ? c.input.s.trim().split(/\s+/u).length : 0);
/** Words of a note that ends without a stop, where no choice has half as many. */
const NOTE = 6;

/** Whether the formulas of a row read its own cell in this column, "=SUMIF(…,A2,…)"; null where it has none. */
function readsOwn(sheet: SheetModel, row: number, col: number): boolean | null {
  const all = sheet.cells.row(row).flatMap((c) => (c.formula === null ? [] : [c.formula]));
  return all.length === 0 ? null : all.some((f) => f.refs.some((r) => r.kind === "cell" && r.sheet === null && r.range.top === row && r.range.left === col));
}

function grownUnder(was: WorkbookModel, now: WorkbookModel, before: ReadonlyMap<SheetModel, SheetModel>, host: SheetModel, rule: Validation): Grown[] {
  if (rule.type !== "list" || rule.listValues !== null) return [];
  const read = listRange(now, host, rule.formula1);
  const sheet = read?.sheet == null ? host : now.sheets.find((s) => s.key === read.sheet);
  const old = sheet === undefined ? undefined : before.get(sheet);
  if (read === null || sheet === undefined || old === undefined || read.range.left !== read.range.right) return [];
  const { top, bottom, left: col } = read.range;
  const last = sheet.cells.get(bottom, col);
  if (last === undefined || !isFilled(last)) return [];
  // An entry that the column held before was moved there with the rest: that the range stayed is said by another finder.
  const had = new Set(old.cells.rowNumbers().flatMap((r) => old.cells.get(r, col) ?? []).map((c) => shownIn(was, c).toLowerCase()));
  const most = Math.max(...Array.from({ length: bottom - top + 1 }, (_, k) => wordsIn(sheet.cells.get(top + k, col))));
  // "No kind given" sums what has none, where the row of each choice sums that choice.
  const isOther = (c: CellModel): boolean => (wordsIn(c) >= NOTE && wordsIn(c) > 2 * most) || (readsOwn(sheet, c.at.row, col) === false && readsOwn(sheet, bottom, col) === true);
  const entries: CellModel[] = [];
  for (let row = bottom + 1; ; row++) {
    const c = sheet.cells.get(row, col);
    if (!isEntry(c, last.input.kind) || isOther(c) || isTotal(sheet, row) || isFilled(old.cells.get(row, col)) || had.has(shownIn(now, c).toLowerCase())) break;
    entries.push(c);
  }
  // With something else right under them they are no end of this list.
  const under = sheet.cells.get(bottom + entries.length + 1, col);
  return entries.length === 0 || isFilled(under) ? [] : [{ host, rule, sheet, reads: { top, bottom, left: col, right: col }, entries }];
}

const found = new WeakMap<BookLook, readonly Grown[]>();
/** The drop-down lists of a workbook that leave out what the change put under their choices. */
export function grownLists(look: BookLook): readonly Grown[] {
  const known = found.get(look);
  if (known !== undefined || look.was === null) return known ?? [];
  const [was, now] = [look.was.model, look.now.model];
  const before = new Map([...sheetsNow(was, now)].map(([old, s]) => [s, old] as const));
  const all = now.sheets.flatMap((host) => host.validations.flatMap((rule) => grownUnder(was, now, before, host, rule)));
  found.set(look, all);
  return all;
}

/** Whether `value` is one of the entries that such a list leaves out. */
export const isUnder = (now: WorkbookModel, g: Grown, value: string): boolean => g.entries.some((c) => same(shownIn(now, c), value.trim()));

function finding(now: WorkbookModel, all: readonly Grown[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const { host, sheet, reads, entries, rule } = first;
  const names = entries.map((c) => `"${shownIn(now, c)}"`);
  const said = names.length > NAMED ? `${names.slice(0, NAMED).join(", ")} and ${names.length - NAMED} more` : listed(names);
  const one = all.length === 1 && rule.at.length === 1;
  const on = `${quoteSheet(sheet.name)}!`;
  const col = `$${columnLetters(reads.left)}`;
  const whole = `${on}${col}$${reads.top}:${col}$${reads.bottom + entries.length}`;
  const by = now.names.find((n) => same(n.name, rule.formula1.replace(/^=/u, "")));
  const places = all.flatMap((g) => g.rule.at.map((r) => `${g.host === host ? "" : `${quoteSheet(g.host.name)}!`}${formatA1(r, null).replace(":", " to ")}`));
  const where = places.length > NAMED ? `${places.slice(0, NAMED).join(", ")} and ${places.length - NAMED} more` : listed(places);
  const under = `${sheet === host ? "" : on}${placesOf(entries.map((c) => c.at))}`;
  return [{
    ...{ key: `list ends above ${sheet.name} ${formatA1(reads, null)}`, at: `sheet "${host.name}", ${where}`, rank: 1 },
    seen: `${one ? "its drop-down list does" : "their drop-down lists do"} not offer ${said}, put in under ${one ? "its" : "their"} choices at ${under}: ${one ? "it reads" : "they read"} ${by === undefined ? "" : `${by.name}, `}${on}${formatA1(reads, null)}`,
    fix: by === undefined ? `Have ${one ? "it" : "them"} read =${whole} (openpyxl: formula1 of the DataValidation)` : `Have the name "${by.name}" stand for ${whole}`,
  }];
}

export const listsShort = (look: BookLook): Finding[] =>
  [...Map.groupBy(grownLists(look), (g) => `${g.sheet.key} ${formatA1(g.reads, null)}`).values()].flatMap((all) => finding(look.now.model, all));
