// Hours that Excel holds as parts of a day: their total under "h:mm", which leaves out every full day, 45 hours as
// "21:00"; hours times a rate, 7:30 at 12 an hour, which come to 3.75, a 24th of the pay; a shift over midnight, whose
// end less its start is below nothing and shows as "#####"; and lengths that are the start less the end in every row.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places, shownValue } from "../../core/calc/index.ts";
import { functionName, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import { formatKind, showsHours, type CellModel, type WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import type { Finding } from "./things.ts";

const TOTAL = /^\s*(?:SUM|SUMIFS?|SUBTOTAL)\([^()]*\)\s*$/iu;
/** Whoever writes one of these knows that hours are parts of a day. */
const KNOWS = /(?<![\d.])(?:24|48|96|1440|3600|86400)(?![\d.])|\b(?:HOUR|MINUTE|SECOND|TIME|TIMEVALUE|TEXT|DAY|DAYS|INT|MOD)\(/iu;
/** A price for a whole day is right so. */
const DAILY = /(?<!\p{L})(?:days?|daily|nights?|tage?|nacht|jours?|nuits?|días?|noches?)(?!\p{L})/iu;
/** What is never below nothing: "Days taken", "Nights"; and what may be, as "Days left" once a day is past. */
const LENGTH = /(?<!\p{L})(?:days?|nights?|weeks?|hours?|duration|length|age|tage?|nächte|dauer|jours?|nuits?|durée|días?|noches?)(?!\p{L})/iu;
const EITHER = /(?<!\p{L})(?:left|late|early|until|till|to go|over\p{L}*|remain\p{L}*|ahead|behind|differ\p{L}*|varian\p{L}*|chang\p{L}*|slip\p{L}*|delay\p{L}*|due|against|minus|less|more|balance|net|lead|lag|früh\p{L}*|spät\p{L}*|verspät\p{L}*|rest\p{L}*|bis|retard|avance|avant)(?!\p{L})|[+±Δ]/iu;
/** One cell less another, `C2-B2`. */
const LESS = /^\s*\(?\$?[A-Z]{1,3}\$?\d+\s*-\s*\$?[A-Z]{1,3}\$?\d+\)?\s*$/iu;
const BETWEEN = /^\s*(?:NETWORKDAYS|DAYS)\([^()]*\)\s*$/iu;
/** Rows that make it no chance that each is below nothing. */
const ROWS = 3;
/** Days from which on a number is no length of time but a date. */
const DATE = 1000;
const HOURS = 24;

type Cells = (sheet: string, cells: readonly CellAt[]) => string;
const one = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);
/** "45:30" for 1.8958 days. */
const hoursOf = (days: number): string => ((all) => `${Math.floor(all / 60)}:${String(all % 60).padStart(2, "0")}`)(Math.round(days * HOURS * 60));

/** The factors of each product in a formula: E2 and 12 of `ROUND(E2*12,2)`. */
function products(root: FormulaNode, t: Tokens): FormulaNode[][] {
  const out: FormulaNode[][] = [];
  const factors = (n: FormulaNode): FormulaNode[] => { const x = inner(n); return x.kind === "binary" && x.op === "*" ? [...factors(x.left), ...factors(x.right)] : [x]; };
  const walk = (n: FormulaNode): void => {
    const x = inner(n);
    const all = x.kind === "call" && functionName(x.name) === "SUMPRODUCT" ? x.args.flatMap((a) => (a === null ? [] : factors(a))) : factors(x);
    if (all.length > 1) out.push(all);
    (all.length > 1 ? all : [x]).forEach((f) => childrenOf(f).forEach(walk));
  };
  walk(root);
  return out;
}

/** `worked`: what formulas without a value come to. `cellsOn` says cells as a person does. */
export function hoursAmiss(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: Cells, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const codeOf = (c: CellModel): string => model.styles.xf(c.xf)?.code ?? "General";
  const isTime = (c: CellModel): boolean => formatKind(codeOf(c)) === "time" && showsHours(codeOf(c));
  const numberIn = (c: CellModel): number | null => { const v = worked.get(c) ?? valueOf(c); return v?.kind === "number" ? v.n : null; };
  const headOver = ({ at }: CellModel): string => {
    const cells = sheets.get(at.sheet)?.cells;
    for (let row = at.row - 1; row > 0; row--) { const c = cells?.get(row, at.col); if (c?.formula === null && c.input.kind === "text") return c.input.s; }
    return "";
  };
  const said = (kind: string, all: readonly { readonly cells: readonly CellModel[]; readonly seen: string; readonly fix: string }[]): Finding[] =>
    [...Map.groupBy(all, ({ cells: [c] }) => `${c?.at.sheet} ${c?.at.row}`).values()].flatMap((same): Finding[] => {
      const [first] = same;
      const at = first?.cells[0]?.at;
      if (first === undefined || at === undefined) return [];
      const name = sheets.get(at.sheet)?.name ?? "";
      return [{ key: `hours ${kind} ${name} ${at.row} ${at.col}`, at: cellsOn(name, [...new Set(same.flatMap((f) => f.cells.map((c) => c.at)))]), seen: first.seen, fix: first.fix, rank: 1 }];
    });

  const totals = treesIn(model, TOTAL, isNew).flatMap(({ cells }) => {
    const cut = cells.filter((c) => { const n = numberIn(c) ?? 0; return isTime(c) && !/\[[hms]+\]/iu.test(codeOf(c)) && n >= 1 && n < DATE; });
    const [first] = cut;
    const n = first === undefined ? null : numberIn(first);
    if (first === undefined || n === null) return [];
    return [{ cells: cut, seen: `the hours add up to ${hoursOf(n)}, and the format "${codeOf(first)}" leaves out each full day: ${one(first)} shows "${shownValue(model, first, { kind: "number", n })}"`, fix: 'Give the cells the format "[h]:mm", which counts on past 24 hours' }];
  });

  const paid = treesIn(model, /\*|SUMPRODUCT\(/iu, isNew).flatMap(({ cell, cells, root, t }) => {
    const stored = cell.formula?.stored ?? "";
    if (KNOWS.test(stored) || ["time", "date", "percent"].includes(formatKind(codeOf(cell))) || DAILY.test(headOver(cell))) return [];
    return products(root, t).flatMap((factors) => {
      const read = factors.map((f) => { const r = places.range(f, t, cell.at); return r === null ? null : places.cell(r); });
      const hours = read.filter((c) => c !== null && isTime(c));
      const [time] = hours;
      const days = time == null ? null : numberIn(time);
      const others = factors.filter((_, k) => read[k] !== time);
      const areRates = others.every((f, k) => { const c = read.filter((x) => x !== time)[k]; return c == null ? literalValue(inner(f), t)?.kind === "number" : numberIn(c) !== null && numberIn(c) !== HOURS && !showsHours(codeOf(c)) && !["percent", "date"].includes(formatKind(codeOf(c))) && !DAILY.test(headOver(c)); });
      if (time == null || days === null || hours.length > 1 || days <= 0 || days >= DATE || !areRates) return [];
      const n = numberIn(cell);
      const comes = n === null ? "" : `, so that ${one(cell)} comes to ${shownValue(model, cell, { kind: "number", n })}`;
      return [{ cells, seen: `\`=${stored}\` takes the hours in ${one(time)} for what Excel holds, a part of a day: ${hoursOf(days)} is ${Number(days.toFixed(4))} there${comes}, a 24th of what is meant`, fix: "Multiply by 24 as well" }];
    }).slice(0, 1);
  });
  const below = model.date1904 ? [] : treesIn(model, /-|DAYS\(/iu, isNew).flatMap(({ cell, cells }) => {
    const under = cells.filter((c) => (numberIn(c) ?? 0) < 0);
    const [first, stored] = [under[0], cell.formula?.stored ?? ""];
    const n = first === undefined ? null : numberIn(first);
    if (first === undefined || n === null) return [];
    if (isTime(first) && LESS.test(stored)) {
      const own = first.formula?.stored.trim() ?? "";
      return [{ cells: under, seen: `the end stands before the start, as in a shift over midnight, and Excel shows a time below nothing as "#####" (${one(first)}: \`=${own}\`)`, fix: `Have it go on past midnight, \`=MOD(${own},1)\`` }];
    }
    const head = headOver(first);
    if (under.length < ROWS || under.length < cells.length || !(LESS.test(stored) || BETWEEN.test(stored)) || !LENGTH.test(head) || EITHER.test(head)) return [];
    return [{ cells: under, seen: `under "${head.trim()}" every row is below nothing, ${n} in ${one(first)}: \`=${stored}\` takes the end from the start`, fix: "Turn the two round" }];
  });
  return [...said("cut", totals), ...said("paid", paid), ...said("below", below)];
}
