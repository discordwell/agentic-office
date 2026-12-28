// A formula's text cut at the rows it names, so that the formula of another row of its column is told from it, or written,
// by the numbers alone.
import { MAX_ROWS } from "@agentic-office/types";
import { refText, type RefToken } from "./print.ts";
import type { Tokens } from "./syntax.ts";

/** A row that a formula names: with a $ the row itself, else so many from the formula's own. */
export interface RowSlot {
  readonly abs: boolean;
  readonly n: number;
  /** The reference it stands in, and whether it is the second row of a range, whose first is the slot before it. */
  readonly of: RefToken;
  readonly isEnd: boolean;
  /** The reference is written as one is printed: "a1" is not. */
  readonly isPrinted: boolean;
}
export interface RowPattern {
  /** The text before each slot, and behind the last. */
  readonly between: readonly string[];
  readonly slots: readonly RowSlot[];
}

const CELL = /^(.*[^\d])(\d+)$/su;
const AREA = /^(.*?[^\d])(\d+)(:\$?[A-Za-z]{1,3}\$?)(\d+)$/su;

/** The pattern of a formula in this row; null for one that names whole rows, or rows in a way that is not cut so. */
export function rowPattern({ list, text }: Tokens, row: number): RowPattern | null {
  const between = [""];
  const slots: RowSlot[] = [];
  const say = (s: string): void => void (between[between.length - 1] += s);
  const name = (r: { readonly n: number; readonly abs: boolean }, of: RefToken, isEnd: boolean, isPrinted: boolean): void => {
    slots.push({ abs: r.abs, n: r.abs ? r.n : r.n - row, of, isEnd, isPrinted });
    between.push("");
  };
  for (const t of list) {
    const own = text.slice(t.start, t.end);
    if (t.kind === "ref" && t.target.kind === "rows") return null;
    if (t.kind !== "ref" || (t.target.kind !== "cell" && t.target.kind !== "area")) {
      say(own);
      continue;
    }
    const isPrinted = own === refText(t.prefix, t.target);
    const { a } = t.target;
    const b = t.target.kind === "area" ? t.target.b : null;
    const m = (b === null ? CELL : AREA).exec(own);
    if (m === null || Number(m[2]) !== a.row.n || (b !== null && Number(m[4]) !== b.row.n)) return null;
    say(m[1] ?? "");
    name(a.row, t, false, isPrinted);
    if (b === null) continue;
    say(m[3] ?? "");
    name(b.row, t, true, isPrinted);
  }
  return { between, slots };
}

/** The row that a slot names from a formula in `row`. */
export const slotRow = (s: RowSlot, row: number): number => (s.abs ? s.n : row + s.n);

/** The pattern with a row in each slot. */
export function writtenWith({ between, slots }: RowPattern, row: (s: RowSlot, k: number) => number): string {
  let out = between[0] ?? "";
  for (let k = 0; k < slots.length; k++) out += row(slots[k] as RowSlot, k) + (between[k + 1] ?? "");
  return out;
}

/** Whether `text` is the pattern's formula in this row. */
export function isWrittenIn({ between, slots }: RowPattern, row: number, text: string): boolean {
  let at = 0;
  for (let k = 0; k < between.length; k++) {
    const part = between[k] ?? "";
    if (!text.startsWith(part, at)) return false;
    at += part.length;
    const slot = slots[k];
    if (slot === undefined) break;
    const n = slotRow(slot, row);
    if (n < 1 || n > MAX_ROWS) return false;
    let size = 1;
    for (let x = n; x >= 10; x = Math.floor(x / 10)) size++;
    for (let i = size - 1, x = n; i >= 0; i--, x = Math.floor(x / 10)) if (text.charCodeAt(at + i) !== 0x30 + (x % 10)) return false;
    at += size;
  }
  return at === text.length;
}
