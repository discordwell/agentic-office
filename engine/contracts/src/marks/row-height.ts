// A table row's height in a line's words: a row's line writes [height 143.5 mm] for exactly so high and
// [height at least 20 mm] for at least so high, before its first "|"; a table's line writes [rows 143.5 mm] for every
// row. A length reads in mm, cm, in or pt, and is written back in mm on a metric page, else in pt.
import type { RowHeight } from "@agentic-office/types";

const UNITS: Readonly<Record<string, number>> = { pt: 1, mm: 72 / 25.4, cm: 72 / 2.54, in: 72 };
const HEIGHT = /^(height|rows) (at least )?(\d+(?:[.,]\d+)?) ?(pt|mm|cm|in)$/u;
/** Word's tallest row, 31680 twentieths of a point (MS-OI29500 2.1.180). */
const TALLEST = 1584;

/** The forms a row's height takes, for a refusal to name. */
export const HEIGHT_FORMS =
  "[height 143.5 mm] for exactly so high or [height at least 20 mm], in mm, cm, in or pt";

/** A row's "height …" word, or a table line's "rows …" word for every row, as a height; null for any other word. */
export function heightOf(word: string, lead: "height" | "rows"): RowHeight | null {
  const m = HEIGHT.exec(word.trim());
  if (m === null || m[1] !== lead) return null;
  const size = Number((m[3] ?? "").replace(",", ".")) * (UNITS[m[4] ?? "pt"] ?? 1);
  const points = Math.round(size * 20) / 20;
  if (points <= 0 || points > TALLEST) return null;
  return { points, rule: m[2] === undefined ? "exact" : "atLeast" };
}

/** A row's height as its line's word, to a tenth: in mm where the page is metric, else in points. */
export function heightWord(h: RowHeight, metric: boolean, lead: "height" | "rows" = "height"): string {
  const size = Math.round((metric ? (h.points * 25.4) / 72 : h.points) * 10) / 10;
  return `${lead} ${h.rule === "atLeast" ? "at least " : ""}${size} ${metric ? "mm" : "pt"}`;
}
