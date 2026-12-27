// A table's last row that calls itself the total and does not come to what the rows above it come to: figures a script
// or a model typed. A total may count what the table does not list, round, or take a row off, so a column is told only
// where it lists amounts of money or another column of the table adds up, and where no such cause explains the gap.
import { amountOf, saysTotal } from "../../core/totals.ts";

/** Rows over a total from which on its column is a sum. */
const ROWS = 3;
const MONEY = /\p{Sc}|\b(?:EUR|GBP|USD|NOK|SEK|DKK|CHF|kr)\b/u;
/** Labels of rows that the rows' own sum does not take whole: a part of another row, or what is taken off. */
const APART = /\b(?:of which|including|incl|excl|excluding|not included|optional|less|minus|discount|deposit|paid|credit|refund|davon|abzüglich|hvorav|dont|average|mean|median)\b|\bper\b/iu;

/** The head of a column whose last figure is where it stood in the end. */
const RUNS = /(?<!\p{L})(?:balance|running|cumulative|cum|to date|saldo|solde|kumul\p{L}*)(?!\p{L})/iu;

export interface OffTotal {
  /** The total's row, its cells with " | " between them. */
  readonly row: string;
  readonly says: string;
  /** What the rows above it come to, written as `says` is. */
  readonly comes: string;
  /** The one row without which the total is right, by its first cell; null for none. */
  readonly without: string | null;
}

/** "k" of "£900k", "m" of "£1.2m": such figures add up only where all stand in one. */
const scaleOf = (cell: string): string => /\d\s?(k|m|mn|mio|bn|mrd|tn)\b/iu.exec(cell)?.[1]?.toLowerCase() ?? "";
/** Decimals an amount is written with. */
const decimals = (cell: string): number => /[.,](\d{1,2})(?!\d)(?!.*\d)/u.exec(cell)?.[1]?.length ?? 0;
/** `n` written as `like` is: its signs, its marks between thousands and its decimals. */
function written(n: number, like: string): string {
  const places = decimals(like);
  const [, signs = "", digits = "", after = ""] = /^(\D*)(\d[\d.,'\s\u00a0\u202f]*\d|\d)(\D*)$/u.exec(like.trim()) ?? [];
  const [whole = "", part = ""] = Math.abs(n).toFixed(places).split(".");
  const mark = /\d([.,'\s\u00a0\u202f])\d{3}(?!\d)/u.exec(digits)?.[1] ?? (places > 0 && digits.includes(",") && !digits.includes(".") ? "." : ",");
  const point = places === 0 ? "" : digits.at(-places - 1) ?? ".";
  return `${n < 0 ? "-" : ""}${signs.replace(/[-−(]/gu, "")}${whole.replace(/\B(?=(?:\d{3})+$)/gu, mark)}${point}${part}${after.replace(")", "")}`;
}

/** The columns of a table, its cells row by row, whose total does not come to its rows. */
export function offTotals(rows: readonly (readonly string[])[]): OffTotal[] {
  const [head = [], ...body] = rows;
  const [last = [], above] = [body.at(-1) ?? [], body.slice(0, -1)];
  const label = (last[0] ?? "").trim();
  if (above.length < ROWS || !saysTotal(label) || rows.some((r) => r.length !== head.length)) return [];
  if (above.some((r) => saysTotal(r[0] ?? "") || APART.test(r[0] ?? "")) || APART.test(label)) return [];
  const columns = head.slice(1).flatMap((column, i) => {
    const cells = above.map((r) => (r[i + 1] ?? "").trim());
    const says = (last[i + 1] ?? "").trim();
    const [amounts, total] = [cells.map(amountOf), amountOf(says)];
    if (says === "" || total === null || /%/u.test(says) || !/\d/u.test(says) || amounts.includes(null) || cells.filter((c) => /\d/u.test(c)).length < ROWS || APART.test(column) || RUNS.test(column)) return [];
    if (new Set([says, ...cells].filter((c) => /[1-9]/u.test(c)).map(scaleOf)).size > 1) return [];
    const all = amounts.map((n) => n ?? 0);
    const sum = all.reduce((a, b) => a + b, 0);
    const unit = 10 ** -Math.max(decimals(says), ...cells.map(decimals));
    return [{ says, total, sum, all, unit, isMoney: MONEY.test(says) || MONEY.test(column) || cells.some((c) => MONEY.test(c)) }];
  });
  const right = columns.filter((c) => Math.abs(c.sum - c.total) < c.unit / 2);
  return columns.flatMap((c): OffTotal[] => {
    const off = c.sum - c.total;
    // As many halves of the last digit as there are rows is what rounding takes.
    if (Math.abs(off) <= (c.unit * (c.all.length + 1)) / 2 || (right.length === 0 && !c.isMoney)) return [];
    // A row that is taken off stands there without a minus.
    if (c.all.some((n) => n !== 0 && Math.abs(off - 2 * n) < c.unit / 2)) return [];
    const at = c.all.findIndex((n) => n !== 0 && Math.abs(off - n) < c.unit / 2);
    return [{ row: last.join(" | "), says: c.says, comes: written(c.sum, c.says), without: at < 0 ? null : (above[at]?.[0] ?? "").trim() }];
  });
}
