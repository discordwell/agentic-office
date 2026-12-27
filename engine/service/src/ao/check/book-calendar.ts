// Days, months and years that a formula counts one off, in figures that look right: weekdays named from Monday where
// WEEKDAY counts from Sunday, a weekend that is Friday and Saturday, quarters by INT(MONTH(A2)/3)+1, which puts March
// into the second, a month that stops before its last day, and an age by the years alone.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import { functionName, type FormulaNode, type Tokens } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { wordsBeside } from "./label-says.ts";
import type { Finding } from "./things.ts";

type Cells = (sheet: string, cells: readonly CellAt[]) => string;
type Said = Pick<Finding, "seen" | "fix"> & { readonly why: string };
type Call = Extract<FormulaNode, { readonly kind: "call" }>;

/** The days of the week from Sunday on, by the letters they begin with. */
const WEEKS = ["su mo tu we th fr sa", "so mo di mi do fr sa", "di lu ma me je ve sa", "do lu ma mi ju vi s", "zo ma di wo do vr za", "sø ma ti on to fr lø"].map((w) => w.split(" "));
const QUARTER = /(?:INT\(MONTH\((?<a>[^()]+)\)\/3\)|(?:ROUNDDOWN|TRUNC)\(MONTH\((?<b>[^()]+)\)\/3(?:,0)?\)|QUOTIENT\(MONTH\((?<c>[^()]+)\),3\))\+1(?!\d)/iu;
const YEARS = /^YEAR\((?:TODAY|NOW)\(\)\)-YEAR\((?<born>[^()]+)\)$/iu;
const AGE = /(?<!\p{L})(?:age|aged|how old|alter|âge|edad|leeftijd|alder)(?!\p{L})/iu;
/** A label that names a day before the weekend means these days themselves: "Friday and Saturday". */
const NIGHTS = /(?<!\p{L})(?:fri(?:day)?s?|thu(?:rsday)?s?|freitags?|donnerstags?|vendredi|jeudi)(?!\p{L})/iu;
const BY_YEAR = /(?<!\p{L})(?:(?:this|calendar) year|class(?:es)?|season|jahrgang|saison)(?!\p{L})/iu;
const [DAY, EPOCH] = [86_400_000, Date.UTC(1899, 11, 30)];

const nodes = (n: FormulaNode): FormulaNode[] => [n, ...childrenOf(n).flatMap(nodes)];
const slice = (n: FormulaNode, t: Tokens): string => t.text.slice(t.list[n.from]?.start, t.list[n.to - 1]?.end).trim();
const callOf = (n: FormulaNode | null | undefined, name: string): Call | null => { const x = n == null ? null : inner(n); return x?.kind === "call" && functionName(x.name) === name ? x : null; };
const numberIn = (n: FormulaNode | null | undefined, t: Tokens): number | null => { const v = n == null ? null : literalValue(inner(n), t); return v?.kind === "number" ? v.n : null; };
const wordsIn = (n: FormulaNode | null | undefined, t: Tokens): string | null => { const v = n == null ? null : literalValue(inner(n), t); return v?.kind === "text" ? v.s : null; };
/** Where a WEEKDAY begins its count: 1 with Sunday, 2 with Monday, null where that is not typed. */
const startOf = (w: Call, t: Tokens): number | null => (w.args.length < 2 ? 1 : numberIn(w.args[1], t));

function weekdays(n: FormulaNode, t: Tokens): Said | null {
  if (n.kind === "binary") {
    const [w, to] = [callOf(n.left, "WEEKDAY"), numberIn(n.right, t)];
    if (w === null || startOf(w, t) !== 1 || w.args[0] == null) return null;
    const isEnd = (n.op === ">" && to === 5) || (n.op === ">=" && to === 6);
    const isWork = (n.op === "<" && to === 6) || (n.op === "<=" && to === 5);
    return isEnd || isWork ? { why: "weekend", seen: `\`${slice(n, t)}\` takes ${isEnd ? "Friday and Saturday" : "Sunday to Thursday"}, as WEEKDAY counts from Sunday unless it is told otherwise`, fix: `Write WEEKDAY(${slice(w.args[0], t)},2), which counts from Monday, where the weekend is Saturday and Sunday` } : null;
  }
  const shown = callOf(n, "TEXT");
  const inText = callOf(shown?.args[0], "WEEKDAY");
  if (inText !== null && startOf(inText, t) === 2 && inText.args[0] != null && /^d{3,4}$/iu.test(wordsIn(shown?.args[1], t) ?? ""))
    return { why: "names", seen: `\`${slice(n, t)}\` calls each day by the name of the one before it: to TEXT the day 1 is a Sunday, and WEEKDAY(…,2) gives 1 for a Monday`, fix: `Write TEXT(${slice(inText.args[0], t)},${slice(shown?.args[1] ?? n, t)})` };
  const choose = callOf(n, "CHOOSE");
  const w = callOf(choose?.args[0], "WEEKDAY");
  const start = w === null ? null : startOf(w, t);
  const names = (choose?.args.slice(1) ?? []).map((a) => wordsIn(a, t)?.trim().toLowerCase() ?? "");
  if (w === null || choose === null || (start !== 1 && start !== 2) || names.length !== 7) return null;
  const from = WEEKS.flatMap((week) => week.flatMap((_, r) => (names.every((name, k) => name.startsWith(week[(k + r) % 7] ?? "-")) ? [r] : []))).at(0);
  if (from === undefined || from === start - 1) return null;
  const [day, called] = [["Sunday", "Monday"][start - 1] ?? "", wordsIn(choose.args[1], t) ?? ""];
  return { why: "names", seen: `WEEKDAY gives 1 for a ${day}${start === 1 ? " unless it is told otherwise" : ", as its 2 asks"}, and the names begin with "${called}": each day is called by another's name`, fix: from === 1 ? `Write WEEKDAY(${w.args[0] == null ? "" : slice(w.args[0], t)},2), which counts from Monday` : "Begin the names with the day that counts as 1" };
}

/** `worked`: what formulas without a value come to. `cellsOn` says cells as a person does. */
export function daysOff(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: Cells, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  /** The day an expression gives: a DATE of typed numbers, or a cell that holds one. */
  function dayIn(n: FormulaNode, t: Tokens, at: CellAt): Date | null {
    const [y, m, d] = (callOf(n, "DATE")?.args ?? []).map((a) => numberIn(a, t));
    if (y != null && m != null && d != null) return new Date(Date.UTC(y, m - 1, d));
    const range = places.range(inner(n), t, at);
    const cell = range === null || range.top !== range.bottom || range.left !== range.right ? null : places.cell(range);
    const v = cell === null ? null : (worked.get(cell) ?? valueOf(cell));
    return v?.kind === "number" && v.n > 20_000 && v.n < 80_000 && Number.isInteger(v.n) && !model.date1904 ? new Date(EPOCH + v.n * DAY) : null;
  }
  /** A bound that a condition sets: ">=" and a day. */
  function boundIn(n: FormulaNode | null | undefined, t: Tokens, at: CellAt): { readonly op: string; readonly day: Date } | null {
    const x = n == null ? null : inner(n);
    const op = x?.kind === "binary" && x.op === "&" ? wordsIn(x.left, t)?.trim() : undefined;
    const day = x?.kind === "binary" && op !== undefined ? dayIn(x.right, t, at) : null;
    return op === undefined || day === null ? null : { op, day };
  }
  const isFirst = (d: Date): boolean => d.getUTCDate() === 1;
  const isLast = (d: Date): boolean => isFirst(new Date(d.getTime() + DAY));
  const said = (d: Date): string => d.toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" });
  function monthCut(n: FormulaNode, t: Tokens, at: CellAt): Said | null {
    const name = n.kind === "call" ? functionName(n.name) : "";
    const from = /^(?:SUM|AVERAGE|MAX|MIN)IFS$/u.test(name) ? 1 : name === "COUNTIFS" ? 0 : null;
    if (n.kind !== "call" || from === null) return null;
    const bounds = n.args.flatMap((a, k) => { const b = k >= from && (k - from) % 2 === 0 ? boundIn(n.args[k + 1], t, at) : null; return a === null || b === null ? [] : [{ ...b, of: slice(a, t).replace(/[$\s]/gu, "") }]; });
    const low = bounds.find((b) => b.op.startsWith(">"));
    const high = bounds.find((b) => b.op.startsWith("<") && b.op !== "<>" && b.of === low?.of);
    if (low === undefined || high === undefined || !isFirst(low.day) || !isLast(high.day) || low.day > high.day) return null;
    const out = [...(low.op === ">" ? [{ day: low.day, op: ">" }] : []), ...(high.op === "<" ? [{ day: high.day, op: "<" }] : [])];
    const [one, two] = out;
    if (one === undefined) return null;
    return { why: "month", seen: `it takes the days from ${said(low.day)} to ${said(high.day)} and leaves out ${two === undefined ? said(one.day) : "both of them"}, as "${one.op}" does not take the day itself`, fix: two === undefined ? `Write "${one.op}=" for "${one.op}"` : 'Write ">=" and "<="' };
  }
  const headOver = ({ at }: CellModel): string => {
    const cells = sheets.get(at.sheet)?.cells;
    for (let row = at.row - 1; row > 0; row--) { const c = cells?.get(row, at.col); if (c?.formula === null && c.input.kind === "text") return c.input.s; }
    return "";
  };

  const found = treesIn(model, /WEEKDAY\(|MONTH\(|YEAR\(|IFS\(/iu, isNew).flatMap(({ cell, cells, root, t }): { readonly cell: CellModel; readonly cells: readonly CellModel[]; readonly said: Said }[] => {
    const tight = t.text.replace(/\s/gu, "");
    const quarter = QUARTER.exec(tight);
    const of = Object.values(quarter?.groups ?? {}).find((x) => x !== undefined);
    // Winter stands first and last among the five of CHOOSE(INT(MONTH(A2)/3)+1, …).
    const isSeason = nodes(root).some((n) => callOf(n, "CHOOSE")?.args.length === 6);
    if (quarter !== null && of !== undefined && !isSeason) return [{ cell, cells, said: { why: "quarter", seen: `\`${quarter[0]}\` puts March, June and September into the quarter after their own, and December into a fifth`, fix: `Write ROUNDUP(MONTH(${of})/3,0)` } }];
    const born = YEARS.exec(tight)?.groups?.["born"];
    if (born !== undefined && AGE.test(headOver(cell)) && !BY_YEAR.test(headOver(cell))) return [{ cell, cells, said: { why: "age", seen: `\`=${t.text}\` counts the years alone, and gives a year too many to all whose birthday is still to come this year`, fix: `Write DATEDIF(${born},TODAY(),"Y")` } }];
    const isNights = NIGHTS.test(headOver(cell)) || cell.formula?.refs.some((r) => { const on = r.kind === "cell" ? sheets.get(r.sheet ?? cell.at.sheet) : undefined; return r.kind === "cell" && on !== undefined && NIGHTS.test(wordsBeside(on, { row: r.range.top, col: r.range.left })); }) === true;
    for (const n of nodes(root)) {
      const amiss = (isNights ? null : weekdays(n, t)) ?? monthCut(n, t, cell.at);
      if (amiss !== null) return [{ cell, cells, said: amiss }];
    }
    return [];
  });
  return [...Map.groupBy(found, ({ cell, said: s }) => `${cell.at.sheet} ${cell.at.col} ${s.why}`)].flatMap(([key, all]): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const cells = [...new Set(all.flatMap((f) => f.cells.map((c) => c.at)))];
    const { at } = first.cell;
    const one = cells.length > 1 ? ` (${formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null)})` : "";
    return [{ key: `days off ${key}`, at: cellsOn(sheets.get(at.sheet)?.name ?? "", cells), seen: `${first.said.seen}${one}`, fix: first.said.fix, rank: 1 }];
  });
}
