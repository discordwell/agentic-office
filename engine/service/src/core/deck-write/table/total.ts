// Whether a new table's last row is the total of the rows above it, which its style sets apart, bold under a rule: its
// label says so, or its figures are the sums of theirs.
import type { NewTable } from "@agentic-office/types";
import type { TableLook } from "./look.ts";

/** A cell's amount past its currency, unit and marks, "£1,250", "12.5 %"; 0 for a cell that says there is none. */
function amountOf(cell: string): number | null {
  const text = cell.replace(/[*_\s\u00a0\u202f']/gu, "");
  if (/^[-–—]?$/u.test(text)) return 0;
  const m = /^(\(|[-−+])?\D{0,4}?([-−])?(\d[\d.,]*)\D{0,12}$/u.exec(text);
  if (m === null) return null;
  const digits = m[3] ?? "";
  const part = /[.,](\d+)$/u.exec(digits)?.[1] ?? "";
  // One kind of mark before three figures parts thousands; any other last mark parts the decimals.
  const whole = part.length === 3 || part === "";
  const n = whole ? Number(digits.replace(/[.,]/gu, "")) : Number(`${digits.slice(0, -part.length - 1).replace(/[.,]/gu, "")}.${part}`);
  return m[1] === "(" || /[-−]/u.test(`${m[1] ?? ""}${m[2] ?? ""}`) ? -n : n;
}

/** Whether `last` is the sum of two amounts or more, shares that make 100 % give or take their rounding. */
function sums(above: readonly (number | null)[], last: number | null, share: boolean): boolean {
  if (last === null || last === 0 || above.includes(null)) return false;
  const all = above.map((n) => n ?? 0);
  if (all.filter((n) => n !== 0).length < 2) return false;
  const off = Math.abs(all.reduce((a, b) => a + b, 0) - last);
  return off < 1e-6 || (share && last === 100 && off <= 1);
}

/** Whether the last row of these totals the others: by its label, or by a column of three amounts or two columns. */
export function isTotalled(rows: readonly (readonly string[])[], header: boolean): boolean {
  const body = rows.slice(header ? 1 : 0);
  const [last, above] = [body.at(-1) ?? [], body.slice(0, -1)];
  const label = (last[0] ?? "").trim();
  // A row named by a figure or a period, "Q4" or "2031", is one of the others.
  if (above.length < 2 || (label !== "" && amountOf(label) !== null)) return false;
  if (/\btotals?\b/iu.test(label)) return true;
  const columns = last.slice(1).filter((cell, i) => sums(above.map((r) => amountOf(r[i + 1] ?? "")), amountOf(cell), cell.includes("%")));
  return columns.length > 1 || (columns.length === 1 && above.length > 2);
}

/** The look of a new table of ao's own form, its last row set apart where it is the total and nowhere else. */
export function withTotal(look: TableLook, t: NewTable): TableLook {
  if (!look.grows) return look;
  const flags = look.flags.replace(' lastRow="1"', "");
  return { ...look, flags: isTotalled(t.rows, t.header) ? `${flags} lastRow="1"` : flags };
}
