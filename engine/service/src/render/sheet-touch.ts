// A column's right-aligned values printed against the next column's left-aligned text: the read of the cells
// (core/regions/touching.ts) names the rows where only the cells' padding parts them, and a drawn page shows the two
// as one run of text, "02 Jan 2026 Q1", which the line reader parts only at a gap of 1.6 em or more.
import type { LayoutNote } from "@agentic-office/contracts/render";
import { columnLetters } from "@agentic-office/types";
import { normal } from "./pages.ts";
import type { Touching } from "../core/regions/touching.ts";
import type { DrawnLine } from "./facts.ts";

/** Rows looked for, per pair of columns: a long sheet repeats one look. */
const LOOKED = 1000;

/** Each sheet's touching columns, looked for on every page: the run of two cells' texts names its rows. */
export function touchNotes(
  sheets: readonly { readonly name: string; readonly touching: readonly Touching[] }[],
  body: readonly (readonly DrawnLine[])[],
): LayoutNote[] {
  const lines = body.flatMap((page, i) => page.map((l) => ({ page: i + 1, text: normal(l.text) })));
  return sheets.flatMap((s) => s.touching.flatMap((t) => touchNote(s.name, t, lines)));
}

function touchNote(
  name: string,
  t: Touching,
  lines: readonly { readonly page: number; readonly text: string }[],
): LayoutNote[] {
  const looked = t.rows.slice(0, LOOKED);
  const found = looked.flatMap((r) => {
    const run = normal(r.left) + normal(r.right);
    const at = lines.find((l) => l.text.includes(run));
    return at === undefined ? [] : [{ ...r, page: at.page }];
  });
  const first = found[0];
  const last = found.at(-1);
  if (first === undefined || last === undefined) return [];
  const [a, b] = [columnLetters(t.col), columnLetters(t.col + 1)];
  const rows = first.row === last.row ? `row ${first.row}` : `rows ${first.row} to ${last.row}`;
  const of = t.rows.length > LOOKED ? ` of the first ${LOOKED}` : "";
  return [
    {
      kind: "touching_text",
      page: first.page,
      text: `sheet ${JSON.stringify(name)} ${rows}: column ${a}'s right-aligned values print against column ${b}'s left-aligned text on ${found.length}${of} ${found.length === 1 ? "row" : "rows"}, read as one ("${first.left} ${first.right}"); send sheet.format align "center" for column ${a}, or "left" with a width that leaves room`,
    },
  ];
}
