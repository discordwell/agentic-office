// An entry typed into a contents list that the page prints already, whole or without its number: it is not printed
// twice, and gets what it lacks of what the entries beside it have.
import type { Page } from "../words/page.ts";
import { titled } from "./aim.ts";
import { entryOfLine, type EntryWords, type NewLine } from "./lines.ts";
import type { Like } from "./pattern.ts";
import { sizeOf, type Among, type RowAt } from "./rows.ts";

export interface There {
  readonly row: RowAt;
  /** The number it says; null for none. */
  readonly number: string | null;
}

const LEADER = /[\s.…·_‥]+$/u;
const SAID = /^(.*?\S)[\s.…·_‥]+(\d{1,4}|[ivxlc]+)$/u;
const textOf = (p: Page, r: RowAt): string => r.cells.flat().map((k) => p.page.lines[k]?.text.trim() ?? "").join(" ");

/** The rows round an entry, past one that says its title already. */
export function besides(p: Page, among: Among, l: NewLine): Among {
  const now = entryOfLine(l);
  const { rows, over, next } = among;
  const says = (r: RowAt | null): boolean => {
    const text = r === null ? "" : textOf(p, r);
    return now !== null && titled(SAID.exec(text)?.[1] ?? text.replace(LEADER, "")) === titled(now.title);
  };
  const past = (r: RowAt | null, by: 1 | -1): RowAt | null => (r !== null && rows.includes(r) && says(r) ? (rows[rows.indexOf(r) + by] ?? null) : r);
  return { rows, over: past(over, -1), next: past(next, 1) };
}

/** Whether rows like it are a contents list's: with dots, or links. */
export const inContents = (p: Page, like: Like): boolean =>
  like.entry !== null &&
  (like.how.kind === "entry" ||
    p.links.some((r) => (r.top + r.bottom) / 2 > like.row.rect.top && (r.top + r.bottom) / 2 < like.row.rect.bottom));

/** The row of the page that says the title of an entry already; null where none does. */
export function thereOf(p: Page, rows: readonly RowAt[], l: NewLine, now: EntryWords, like: Like): There | null {
  const size = sizeOf(p.page.lines[like.row.cells[0]?.[0] ?? -1]);
  for (const row of rows) {
    const text = textOf(p, row);
    const [, title, number] = SAID.exec(text) ?? [];
    if (title !== undefined && number !== undefined && titled(title) === titled(now.title)) return { row, number };
    // Words alone are an entry with no number where they start as the entries do, in letters as large.
    const beside = Math.abs(row.rect.x0 - like.row.rect.x0) < 2 && Math.abs(sizeOf(p.page.lines[row.cells[0]?.[0] ?? -1]) - size) < 0.6;
    if ((beside || l.mends === true) && titled(text.replace(LEADER, "")) === titled(now.title)) return { row, number: null };
  }
  return null;
}
