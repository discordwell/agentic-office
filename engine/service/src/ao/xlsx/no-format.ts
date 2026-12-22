// Figures a new sheet shows with every decimal they have, 0.354838710, beside cells whose numbers have a format: a
// formula whose cells give it none keeps General. The receipt names them once, with a line of format.md for them.
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, quoteSheet } from "@agentic-office/types";

/** Runs of cells the receipt names; past this many the rest are counted. */
const NAMED = 4;
/** The most cells of a range a formula reads that are looked through for one with a format. */
const LOOKED = 200;

const codeOf = (model: WorkbookModel, c: CellModel): string =>
  model.styles.xf(c.xf)?.code ?? "General";

/** Whether a formula's number has more than two decimals and no format, as 0.354838 has and 0.35 has not. */
function bare(model: WorkbookModel, c: CellModel): boolean {
  const v = valueOf(c);
  if (c.formula === null || v?.kind !== "number" || codeOf(model, c) !== "General") return false;
  const cents = v.n * 100;
  return Math.abs(cents - Math.round(cents)) > 1e-6 * Math.max(1, Math.abs(cents));
}

/** The formats of the numbers a formula reads, on any sheet. */
function formatsRead(model: WorkbookModel, s: SheetModel, c: CellModel): Set<string> {
  const out = new Set<string>();
  for (const ref of c.formula?.refs ?? []) {
    if (ref.kind !== "cell" && ref.kind !== "range") continue;
    const from = ref.sheet === null ? s : model.sheets.find((x) => x.key === ref.sheet);
    const { top, left, bottom, right } = ref.range;
    if (from === undefined || (bottom - top + 1) * (right - left + 1) > LOOKED) continue;
    for (let row = top; row <= bottom; row++)
      for (let col = left; col <= right; col++) {
        const x = from.cells.get(row, col);
        if (x !== undefined && valueOf(x)?.kind === "number") out.add(codeOf(model, x));
      }
  }
  return out;
}

interface Run {
  readonly sheet: SheetModel;
  readonly col: number;
  readonly top: number;
  bottom: number;
  readonly first: number;
  /** The one format of the cells it reads, which a sum of them takes; null where they have several or it divides. */
  readonly code: string | null;
}

function runsOn(model: WorkbookModel, s: SheetModel): Run[] {
  const runs: Run[] = [];
  const open = new Map<number, Run>();
  for (const row of s.cells.rowNumbers())
    for (const c of s.cells.row(row)) {
      if (!bare(model, c)) continue;
      const read = [...formatsRead(model, s, c)];
      const [one] = read;
      if (read.every((x) => x === "General")) continue;
      const code = read.length === 1 && !(c.formula?.stored ?? "").includes("/") ? (one ?? null) : null;
      const last = open.get(c.at.col);
      if (last?.bottom === row - 1 && last.code === code) {
        last.bottom = row;
        continue;
      }
      const v = valueOf(c);
      const run = { sheet: s, col: c.at.col, top: row, bottom: row, first: v?.kind === "number" ? v.n : 0, code };
      runs.push(run);
      open.set(c.at.col, run);
    }
  return runs;
}

/** The receipt's line of the figures with no format on the sheets a save made; none for none. */
export function noFormatSaid(before: WorkbookModel, after: WorkbookModel): string[] {
  const held = new Set(before.sheets.filter((s) => s.cells.count > 0).map((s) => s.key));
  const runs = after.sheets
    .filter((s) => s.kind === "worksheet" && !held.has(s.key))
    .flatMap((s) => runsOn(after, s));
  const [first] = runs;
  if (first === undefined) return [];
  const rangeOf = (r: Run): string =>
    formatA1({ top: r.top, left: r.col, bottom: r.bottom, right: r.col }, null);
  const named = runs.slice(0, NAMED).map((r) => `${quoteSheet(r.sheet.name)}!${rangeOf(r)}`);
  const more = runs.length > NAMED ? ` and ${runs.length - NAMED} more` : "";
  const line = `${rangeOf(first)}: number ${first.code ?? "0.00"}`;
  return [
    `no number format on ${named.join(", ")}${more}, which show every decimal, as ${first.first}, where the cells they read have one: write one, as \`${line}\` (or \`0%\` for a share) under ## ${first.sheet.name} in format.md`,
  ];
}
