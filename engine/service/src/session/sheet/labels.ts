// Arm wb-label (T1): a cell named by the label in its row and its column's header, as the person said them, folded
// and case-blind, matching one cell of one region. With no sheet it searches every visible worksheet; two matches
// are ambiguous_label, none is label_not_found with the closest labels.
import type { CellItem, RefusalReason } from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { columnLetters, quoteSheet, type CellAt } from "@agentic-office/types";
import { rowLabel } from "../../core/regions/find-hits.ts";
import { regionsOf } from "../../core/regions/index.ts";
import type { CallSheet } from "./names.ts";
import { worksheets } from "./names.ts";
import type { SheetView } from "./types.ts";

const folded = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();

interface Candidate {
  readonly at: string;
  readonly text: string;
}

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] ?? 0;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const was = row[j] ?? 0;
      row[j] = Math.min(was + 1, (row[j - 1] ?? 0) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = was;
    }
  }
  return row[b.length] ?? 0;
}

const closest = (label: string, all: readonly Candidate[]): Candidate[] =>
  [...all]
    .sort(
      (x, y) => distance(folded(label), folded(x.text)) - distance(folded(label), folded(y.text)),
    )
    .slice(0, 3);

/** The cell a label item names, its refusal, or null for an item that names its cell by `at`. */
export function labelTarget(
  view: SheetView,
  c: CellItem,
  call: CallSheet,
  index: number,
): CellAt | RefusalReason | null {
  if (c.row === undefined && c.column === undefined) return null;
  if (c.row === undefined || c.column === undefined)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `cells[${index}]`,
          problem: "a cell named by labels needs both `row` and `column`",
          expected: "row and column, or at",
          didYouMean: null,
        },
      ],
    };
  const model = view.state.model;
  const sheets = worksheets(view).filter((s) =>
    call.named === null ? s.state === "visible" : s.key === call.named,
  );
  const rows: Candidate[] = [];
  const cols: Candidate[] = [];
  const hits: { at: CellAt; row: string }[] = [];
  for (const s of sheets)
    for (const r of regionsOf(s, model)) {
      const name = (a: string): string => `${quoteSheet(s.name)}!${a}`;
      const matchCols = r.columns.filter((p) => {
        if (p.header !== null) cols.push({ at: name(columnLetters(p.col)), text: p.header });
        return p.header !== null && folded(p.header) === folded(c.column ?? "");
      });
      for (let row = r.data.first; row <= r.data.last; row++) {
        const label = rowLabel(s, r, row);
        if (label === null) continue;
        rows.push({ at: name(String(row)), text: label });
        if (folded(label) !== folded(c.row)) continue;
        for (const p of matchCols)
          hits.push({ at: { sheet: s.key, row, col: p.col }, row: `row ${row} "${label}"` });
      }
    }
  const [only, ...more] = hits;
  if (only !== undefined && more.length === 0) return only.at;
  if (hits.length > 1)
    return {
      code: "ambiguous_label",
      axis: "row",
      label: c.row,
      matches: hits.map((h) => ({
        at: `${quoteSheet(sheets.find((s) => s.key === h.at.sheet)?.name ?? "")}!${columnLetters(h.at.col)}${h.at.row}`,
        row: h.row,
      })),
    };
  const rowFound = rows.some((r) => folded(r.text) === folded(c.row ?? ""));
  return rowFound
    ? { code: "label_not_found", axis: "column", label: c.column, closest: closest(c.column, cols) }
    : { code: "label_not_found", axis: "row", label: c.row, closest: closest(c.row, rows) };
}
