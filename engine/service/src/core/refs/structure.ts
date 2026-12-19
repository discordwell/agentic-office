// A structural op's facts for the receipt (StructureFact): what moved, every reference it rewrote with its
// holder, every span rule 6 widened, and what went with deleted lines.
import type { StructureFact } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import type { Region, SheetModel } from "../sml/index.ts";
import type { Rewritten } from "./holders.ts";
import type { HolderChange } from "./types.ts";

const REWRITES = 40;
const RANGE_HOLDERS = [
  "merges",
  "conditional",
  "validation",
  "hyperlinks",
  "autofilter",
  "dimension",
  "views",
  "cols",
  "breaks",
  "ignored_errors",
  "protected_ranges",
];

const lineName = (c: HolderChange, n: number): string =>
  c.axis === "row" ? String(n) : columnLetters(n);

function lastLine(sheet: SheetModel, c: HolderChange): number {
  if (c.axis === "row") return Math.max(0, sheet.cells.rowNumbers().at(-1) ?? 0);
  let last = 0;
  for (const r of sheet.cells.rowNumbers())
    last = Math.max(last, sheet.cells.row(r).at(-1)?.at.col ?? 0);
  return last;
}

function what(sheet: SheetModel, c: HolderChange, region: Region | null): string {
  const lines = c.axis === "row" ? "rows" : "columns";
  const n = Math.abs(c.delta);
  const first = lineName(c, c.at);
  const last = lineName(c, c.at + n - 1);
  const span =
    n === 1 ? `${c.axis === "row" ? "row" : "column"} ${first}` : `${lines} ${first} to ${last}`;
  const into = region === null ? "" : `, in region ${region.id}`;
  return c.delta > 0 ? `${sheet.name} ${span} inserted${into}` : `${sheet.name} ${span} deleted`;
}

function moved(sheet: SheetModel, c: HolderChange): string {
  const last = lastLine(sheet, c);
  const from = c.delta > 0 ? c.at : c.at - c.delta;
  if (last < from) return "nothing below moved";
  const lines = c.axis === "row" ? "rows" : "columns";
  const name = (n: number): string => lineName(c, n);
  if (last === from) return `${c.axis === "row" ? "row" : "column"} ${name(from)} is now ${name(from + c.delta)}`;
  return `${lines} ${name(from)} to ${name(last)} are now ${name(from + c.delta)} to ${name(last + c.delta)}`;
}

export function structureFact(
  sheet: SheetModel,
  c: HolderChange,
  rw: Rewritten,
  region: Region | null,
  facts: readonly string[],
): StructureFact {
  const ranges = RANGE_HOLDERS.reduce((n, k) => n + (rw.counts[k] ?? 0), 0);
  return {
    op: c.op,
    what: what(sheet, c, region),
    moved: moved(sheet, c),
    rewritten: {
      formulas: rw.counts["cells"] ?? 0,
      names: rw.counts["names"] ?? 0,
      ranges,
      tables: rw.counts["tables"] ?? 0,
      keptParts: 0,
    },
    rewrites: rw.rewrites
      .slice(0, REWRITES)
      .map((r) => ({ at: r.at, holder: r.holder, now: r.now, where: r.where })),
    widened: rw.widened.map((w) => ({ at: w.at, from: w.from, to: w.to })),
    removed: rw.removed,
    facts,
  };
}
