// A figure of a new table that is not what the others of its row make, where it is in nearly all other rows: "Gross" as
// "Basic", "Overtime" and "Bonus" together, "Amount" as "Hours" times "Rate". Figures that a script or a model typed, of
// which one was mistaken, or a few were added up before they were rounded. Certain only that they do not go together:
// the row may hold something else too, so nothing is said where a column has a word for such rows alone.
import { amountOf, saysTotal } from "../../core/totals.ts";

/** Rows that keep it, from which on it is what the column is; and how many keep it for each that does not. */
const ROWS = 5;
const EACH = 4;
/** Columns of figures past which a table is a grid of measurements. */
const COLUMNS = 12;
/** A figure of fewer digits is made by others by chance. */
const DIGITS = 3;
/** A year, a number and a share are no parts of a sum. */
const APART = /(?<!\p{L})(?:year|no|nr|number|id|week|month|day|date|rank|page|row|cum\p{L}*|running|balance|average|mean|median|min|max|target|budget|plan)(?!\p{L})|%|[°#]/iu;

export interface OffRow {
  /** The row's number in the table, from 0 with its heading, and the figure's column. */
  readonly row: number;
  readonly column: number;
  readonly says: string;
  /** What the row's others make, and of what: "1,200, 40 and 0". */
  readonly makes: number;
  readonly of: string;
}
export interface OffRows {
  readonly rows: readonly OffRow[];
  /** `"Basic" to "Bonus" together`, `"Hours" times "Rate"`. */
  readonly by: string;
  readonly made: string;
  /** The rows that keep it. */
  readonly kept: number;
  /** Whether each of them is off by no more than a last digit or two: figures added up before they were rounded. */
  readonly isRounded: boolean;
}

interface Amount {
  readonly n: number;
  readonly text: string;
  readonly step: number;
}
type Row = readonly (Amount | null)[];
interface Rule {
  readonly of: readonly number[];
  readonly how: "sum" | "less" | "times";
}

const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const stepOf = (text: string): number => 10 ** -(/[.,](\d{1,2})(?!\d)(?!.*\d)/u.exec(text)?.[1]?.length ?? 0);
const cellOf = (text: string): Amount | null => {
  const n = /\d/u.test(text) && !text.includes("%") ? amountOf(text.trim()) : null;
  return n === null ? null : { n, text: text.trim(), step: stepOf(text) };
};

const partsOf = (row: Row, { of }: Rule): Amount[] => of.flatMap((c) => row[c] ?? []);
function made(row: Row, rule: Rule): number | null {
  const parts = partsOf(row, rule);
  const [first, ...more] = parts.map((p) => p.n);
  if (first === undefined || parts.length < rule.of.length) return null;
  return more.reduce((n, x) => (rule.how === "times" ? n * x : rule.how === "less" ? n - x : n + x), first);
}
const NONE = 0.0005;
/** The last digit that the row's figures have. */
const lastOf = (row: Row, rule: Rule, own: Amount): number => Math.min(own.step, ...partsOf(row, rule).map((p) => p.step));
/** How far the figure may be from what the others make where each was rounded by itself; a sum of cents is one of cents. */
function give(row: Row, rule: Rule, own: Amount): number {
  const parts = partsOf(row, rule);
  const last = lastOf(row, rule, own);
  if (rule.how !== "times") return last <= 0.01 ? NONE : NONE + ((parts.length + 1) * last) / 2;
  const [a, b] = parts;
  const slack = (p: Amount | undefined, times: Amount | undefined): number => (p === undefined || p.step === 1 ? 0 : (p.step / 2) * Math.abs(times?.n ?? 0));
  return own.step + NONE + slack(a, b) + slack(b, a);
}
/** Whether the row keeps it to the last digit; "about" where it may, as figures do that were rounded. */
function keeps(row: Row, rule: Rule, own: Amount): "yes" | "about" | "no" {
  const by = Math.abs((made(row, rule) ?? Number.NaN) - own.n);
  return by <= (rule.how === "times" ? own.step / 2 : 0) + NONE ? "yes" : by <= give(row, rule, own) ? "about" : "no";
}
const isTelling = (a: Amount): boolean => a.text.replace(/\D/gu, "").length >= DIGITS;

/** The ways in which others may make the column `to`: those beside it on the left as a sum, one less the next, and any two as an amount. */
function rulesFor(to: number, columns: readonly number[]): Rule[] {
  const before = columns.slice(0, columns.indexOf(to));
  const others = columns.filter((c) => c !== to);
  return [
    ...before.slice(0, -1).map((_, i): Rule => ({ of: before.slice(i), how: "sum" })),
    ...before.slice(0, -1).map((a, i): Rule => ({ of: [a, before[i + 1] ?? a], how: "less" })),
    ...others.flatMap((a, i) => others.slice(i + 1).map((b): Rule => ({ of: [a, b], how: "times" }))),
  ];
}

function saidBy(heads: readonly string[], { of, how }: Rule): string {
  const names = of.map((c) => `"${heads[c] ?? ""}"`);
  if (how === "times") return names.join(" times ");
  if (how === "less") return names.join(" less ");
  return names.length === 2 ? `${names.join(" and ")} together` : `${names[0] ?? ""} to ${names.at(-1) ?? ""} together`;
}

/** The figures of a table, its cells row by row, that are not what the others of their row make, by the column. */
export function offRows(rows: readonly (readonly string[])[]): OffRows[] {
  const [heads = [], ...body] = rows.map((r) => r.map((c) => c.trim()));
  if (body.length <= ROWS || heads.length < 3 || rows.some((r) => r.length !== heads.length)) return [];
  const read = body.map((r) => (r.every((c) => c === "") || saysTotal(r[0] ?? "") ? null : r.map(cellOf)));
  const columns = heads.flatMap((h, c) => (h !== "" && !APART.test(h) && read.filter((r) => r?.[c] != null).length >= ROWS ? [c] : []));
  if (columns.length < 3 || columns.length > COLUMNS) return [];
  const found = columns.toReversed().flatMap((to): OffRows[] => {
    const all = read.flatMap((row, k) => (row?.[to] == null || row[to].n === 0 ? [] : [{ row, k, own: row[to] }]));
    if (new Set(all.filter((x) => isTelling(x.own)).map((x) => x.own.n)).size < ROWS) return [];
    const ways = rulesFor(to, columns).flatMap((rule) => {
      const full = all.filter(({ row }) => made(row, rule) !== null);
      const [kept, off] = (["yes", "no"] as const).map((is) => full.filter((x) => keeps(x.row, rule, x.own) === is)) as [typeof full, typeof full];
      const telling = kept.filter(({ row }) => partsOf(row, rule).filter((p) => p.n !== 0 && !(rule.how === "times" && p.n === 1)).length > 1);
      return new Set(telling.map((x) => x.own.n)).size >= ROWS && kept.length >= off.length * EACH ? [{ rule, kept, off }] : [];
    });
    const [way, ...more] = ways;
    // Two ways that part tell nothing, and one that all rows keep is what the column is.
    if (way === undefined || way.off.length === 0 || more.length > 0) return [];
    const { rule, kept, off } = way;
    // A word that such rows alone have in a column says what is otherwise with them.
    const isNoted = off.some(({ k }) => heads.some((_, c) => (body[k]?.[c] ?? "") !== "" && kept.every((x) => (body[x.k]?.[c] ?? "") === "")));
    if (isNoted) return [];
    return [{
      rows: off.map(({ row, k, own }) => ({ row: k + 1, column: to, says: own.text, makes: Number((made(row, rule) ?? 0).toFixed(2)), of: rule.how === "times" ? partsOf(row, rule).map((p) => p.text).join(" times ") : rule.how === "less" ? partsOf(row, rule).map((p) => p.text).join(" less ") : listed(partsOf(row, rule).map((p) => p.text)) })),
      by: saidBy(heads, rule),
      made: heads[to] ?? "",
      kept: kept.length,
      isRounded: off.every(({ row, own }) => Math.abs((made(row, rule) ?? 0) - own.n) <= lastOf(row, rule, own) * 2 + NONE),
    }];
  });
  return found.slice(0, 1);
}
