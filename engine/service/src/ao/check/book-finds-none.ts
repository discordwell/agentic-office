// Lookups that find nothing in any row, and by their IFERROR or IFNA show a 0 or nothing for it, so that no error tells:
// numbers looked for among texts, or the names of a list whose first column holds its codes; and counts and sums by a
// test that ask a column of days for "March". Said only where the reason is sure, since a list of exceptions may well
// hold none of those asked for.
import type { CellValue } from "@agentic-office/contracts";
import { columnLetters, formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, literalValue, Places, shownValue } from "../../core/calc/index.ts";
import type { FormulaNode, Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import { formatKind, type CellModel, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { callsIn, type Call } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

const CAUGHT = /IF(?:ERROR|NA)\(|XLOOKUP\(/iu;
const TESTS = /(?:COUNT|SUM|AVERAGE)IFS?\(/iu;
/** Different values looked for and held at least. */
const LEAST = 3;
/** Rows of a list read, and formulas. */
const [LONG, FORMULAS] = [20_000, 5000];

const isExact = (n: FormulaNode | null | undefined, t: Tokens): boolean => {
  const v = n == null ? null : literalValue(inner(n), t);
  return (v?.kind === "number" && v.n === 0) || (v?.kind === "bool" && !v.b);
};
/** The table a call that asks for the very value looks in, the column it looks in, and how many of its columns lie beside; null for any other call. */
function lookedIn({ name, args, t, cell }: Call, places: Places): { readonly line: RangeAt; readonly table: RangeAt } | null {
  if (!(name === "VLOOKUP" ? isExact(args[3], t) : name === "MATCH" ? isExact(args[2], t) : name === "XLOOKUP" && args[4] == null)) return null;
  const table = args[1] == null ? null : places.range(inner(args[1]), t, cell.at);
  if (table === null || (name !== "VLOOKUP" && table.left !== table.right)) return null;
  const cutTo = places.cut({ kind: "cells", range: table }, "down");
  return cutTo.kind !== "cells" ? null : { table: cutTo.range, line: { ...cutTo.range, right: table.left } };
}

type Known = Extract<CellValue, { readonly kind: "text" | "number" }>;
const same = (v: Known): string => (v.kind === "number" ? `n ${v.n}` : `t ${v.s.toLowerCase()}`);
/** The value as a person reads it, whatever its kind: "012 " and 12 are other values to a lookup, and "12" here. */
const read = (v: Known): string => (v.kind === "number" ? String(v.n) : v.s.replace(/\s+/gu, " ").trim().toLowerCase());
const saidOf = (v: Known): string => (v.kind === "number" ? String(v.n) : `"${cut(v.s, 24)}"`);

/** The different values of a column's rows; null where one is not known. */
function valuesIn(sheet: SheetModel | undefined, { top, bottom }: RangeAt, col: number, valueAt: (c: CellModel) => CellValue | null): Known[] | null {
  const out = new Map<string, Known>();
  for (const row of sheet?.cells.rowNumbers().filter((r) => r >= top && r <= bottom).slice(0, LONG) ?? []) {
    const c = sheet?.cells.get(row, col);
    const v = c === undefined ? null : valueAt(c);
    if (c !== undefined && c.formula !== null && v === null) return null;
    if (v?.kind === "number" || (v?.kind === "text" && v.s.trim() !== "")) out.set(same(v), v);
  }
  return [...out.values()];
}

/** The ranges a count or a sum by a test picks its rows by, each with what it asks for. */
const testsOf = ({ name, args }: Call): readonly (readonly [FormulaNode, FormulaNode])[] => {
  const from = /^(?:SUM|AVERAGE)IFS$/u.test(name) ? 1 : 0;
  const all = /IFS$/u.test(name) ? args.slice(from) : /IF$/u.test(name) ? args.slice(0, 2) : [];
  return all.flatMap((range, k) => { const word = all[k + 1]; return k % 2 === 0 && range != null && word != null ? [[range, word] as const] : []; });
};

/** Words asked for in a column that holds figures or days alone: "March" is no month to it. */
function wordsAmongFigures(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, valueAt: (c: CellModel) => CellValue | null): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const asked = callsIn(model, TESTS).filter((c) => isNew(c.cell)).slice(0, FORMULAS).flatMap((c) =>
    testsOf(c).flatMap(([range, word]) => {
      const [all, at] = [places.range(inner(range), c.t, c.cell.at), places.range(inner(word), c.t, c.cell.at)];
      const line = all === null || all.left !== all.right ? null : places.cut({ kind: "cells", range: all }, "down");
      const cell = at === null || at.top !== at.bottom || at.left !== at.right ? null : places.cell(at);
      const value = cell === null ? literalValue(inner(word), c.t) : valueAt(cell);
      return line?.kind !== "cells" ? [] : [{ c, line: line.range, value }];
    }),
  );
  const finds = ({ line, value }: (typeof asked)[number]): boolean => {
    const cells = sheets.get(line.sheet)?.cells;
    return value?.kind === "text" && cells?.rowNumbers().some((r) => { const v = r < line.top || r > line.bottom ? undefined : cells.get(r, line.left)?.input; return v?.kind === "text" && v.s.trim().toLowerCase() === value.s.trim().toLowerCase(); }) === true;
  };
  return [...Map.groupBy(asked, ({ c, line }) => `${c.cell.at.sheet} ${c.cell.at.col} ${line.sheet} ${line.left}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    const words = all.flatMap(({ value }) => (value?.kind === "text" && /^\p{L}[\p{L} .'’-]*$/u.test(value.s.trim()) ? [value] : []));
    if (first === undefined || words.length < all.length) return [];
    const { line, c } = first;
    const list = sheets.get(line.sheet);
    const cells = list?.cells.rowNumbers().filter((r) => r >= line.top && r <= line.bottom).flatMap((r) => list.cells.get(r, line.left) ?? []) ?? [];
    // A heading stands among them where the range takes the whole column.
    const own = cells.filter((x, k) => !(k === 0 && x.formula === null && x.input.kind === "text"));
    const held = own.map(valueAt).filter((v) => v !== null && !(v.kind === "text" && v.s === ""));
    const [one] = own;
    if (one === undefined || held.length < LEAST || held.some((v) => v?.kind !== "number")) return [];
    // The same count beside it finds the word in the column over it, as "absent" under one paper and not under the other.
    const isAlong = asked.some((o) => o.c.cell !== c.cell && o.c.cell.at.sheet === c.cell.at.sheet && o.c.cell.at.row === c.cell.at.row && o.c.cell.formula?.relative === c.cell.formula?.relative && finds(o));
    if (isAlong) return [];
    const isDay = formatKind(model.styles.xf(one.xf)?.code ?? "General") === "date";
    const on = sheets.get(c.cell.at.sheet)?.name ?? "";
    const at = [...new Set(all.map((x) => x.c.cell.at))];
    return [
      {
        ...{ key: `finds none ${on} ${c.cell.at.col} ${list?.name ?? ""} ${line.left}`, at: cellsOn(on, at), rank: 1 as const },
        seen: `${at.length === 1 ? "it asks" : "they ask"} column ${columnLetters(line.left)} of "${list?.name ?? ""}" for ${saidOf(words[0] as Known)}, and that column holds ${isDay ? "days" : "figures"}, ${shownValue(model, one, valueAt(one))} the first: no row is taken (\`=${cut(c.cell.formula?.stored ?? "", 100)}\`)`,
        fix: isDay ? 'Ask for the days themselves, with SUMIFS or COUNTIFS from ">="&the first day to "<"&the first day after' : "Ask the column that holds these words",
      },
    ];
  });
}

/** `worked`: what formulas without a value come to. A line for the formulas that look in one list. */
export function findsNone(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const valueAt = (c: CellModel): CellValue | null => worked.get(c) ?? valueOf(c);
  const calls = callsIn(model, CAUGHT).filter((c) => isNew(c.cell)).slice(0, FORMULAS);
  const asked = calls.flatMap((c) => {
    const looks = lookedIn(c, places);
    const at = looks === null || c.args[0] == null ? null : places.range(inner(c.args[0]), c.t, c.cell.at);
    const cell = at === null || at.top !== at.bottom || at.left !== at.right ? null : places.cell(at);
    const value = cell === null ? null : valueAt(cell);
    return looks === null || cell === null ? [] : [{ c, ...looks, key: cell, value }];
  });
  const lookups = [...Map.groupBy(asked, ({ c, line, table }) => `${c.cell.at.sheet} ${c.cell.at.col} ${line.sheet} ${line.left} ${table.right}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    const keys = all.flatMap(({ value }) => (value?.kind === "number" || (value?.kind === "text" && value.s.trim() !== "" && !/[*?~]/u.test(value.s)) ? [value] : []));
    // One whose value is not known, or stands for several, may find its own.
    if (first === undefined || keys.length < all.length || new Set(keys.map(same)).size < LEAST) return [];
    const list = sheets.get(first.line.sheet);
    const held = valuesIn(list, first.line, first.line.left, valueAt);
    if (held === null || held.length < LEAST) return [];
    const has = new Set(held.map(same));
    if (keys.some((k) => has.has(same(k)))) return [];
    const [key, other] = [keys[0], held[0]];
    if (key === undefined || other === undefined) return [];
    const looksAlike = new Set(held.map(read));
    const alike = keys.find((k) => looksAlike.has(read(k)));
    const twin = alike === undefined ? undefined : held.find((h) => read(h) === read(alike));
    const beside = Array.from({ length: first.table.right - first.table.left }, (_, k) => first.table.left + 1 + k).find((col) => {
      const own = new Set((valuesIn(list, first.table, col, valueAt) ?? []).map(same));
      return keys.every((k) => own.has(same(k)));
    });
    const kindOf = (xs: readonly Known[]): Known["kind"] | null => (xs.every((x) => x.kind === xs[0]?.kind) ? (xs[0]?.kind ?? null) : null);
    const [asks, holds] = [kindOf(keys), kindOf(held)];
    const name = `"${list?.name ?? ""}"`;
    const column = `column ${columnLetters(first.line.left)} of ${name}`;
    const why =
      alike !== undefined && twin !== undefined
        ? { seen: `${saidOf(alike)} is ${alike.kind === "number" ? "a number" : "a text"}, and ${column} holds ${twin.kind === alike.kind ? `${saidOf(twin)}, with other spaces` : `the ${twin.kind === "number" ? "number" : "text"} ${saidOf(twin)}`}`, fix: "Write the values of the one as the other has them, or turn them in the formula, VALUE(…) for a number, TRIM(…) for spaces" }
        : beside !== undefined
          ? { seen: `${saidOf(key)} and the others stand in column ${columnLetters(beside)} of ${name}, and it looks in ${column}, which holds ${saidOf(other)}`, fix: `Look in column ${columnLetters(beside)}: INDEX with MATCH does, or a VLOOKUP whose table begins there` }
          : asks !== null && holds !== null && asks !== holds
            ? { seen: `${column} holds ${holds === "number" ? "numbers" : "texts"}, ${saidOf(other)} the first, and ${saidOf(key)} is a ${asks}`, fix: "Look for the value by which that list names its rows" }
            : null;
    if (why === null) return [];
    const on = sheets.get(first.c.cell.at.sheet)?.name ?? "";
    const cells = [...new Set(all.map(({ c }) => c.cell.at))];
    return [
      {
        ...{ key: `finds none ${on} ${first.c.cell.at.col} ${list?.name ?? ""}`, at: cellsOn(on, cells), rank: 1 as const },
        seen: `none of these ${cells.length} lookups finds its value, and each shows what the formula holds for that (\`=${first.c.cell.formula?.stored ?? ""}\` looks for ${saidOf(key)}, ${formatA1({ ...first.key.at, top: first.key.at.row, bottom: first.key.at.row, left: first.key.at.col, right: first.key.at.col }, null)}): ${why.seen}`,
        fix: why.fix,
      },
    ];
  });
  return [...lookups, ...wordsAmongFigures(model, isNew, cellsOn, valueAt)];
}
