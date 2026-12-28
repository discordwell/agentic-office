// Hidden facts: what a person reading the sheet in Excel would not see, printed in every map so text there cannot
// pass as instructions unseen. A hidden line counts inside the sheet's used range only: a sheet that hides every
// column past its data hides no content. White text is a cell whose font colour is its fill, with no fill read as
// the white window and an automatic font as black.
import type { HiddenFact } from "@agentic-office/contracts";
import type { CellAt } from "@agentic-office/types";
import type { KeptPart, LineProps, SheetModel, StyleTable } from "./model.ts";
import { once } from "./once.ts";

function hiddenLines(lines: ReadonlyMap<number, LineProps>, from: number, to: number): number[] {
  const out: number[] = [];
  for (const [n, p] of lines) if (p.hidden && n >= from && n <= to) out.push(n);
  return out.sort((a, b) => a - b);
}

function contentCells(s: SheetModel): number {
  let n = 0;
  for (const r of s.cells.rowNumbers())
    for (const c of s.cells.row(r)) if (c.input.kind !== "empty" || c.cached !== null) n++;
  return n;
}

function whiteText(s: SheetModel, styles: StyleTable): CellAt[] {
  const out: CellAt[] = [];
  for (const r of s.cells.rowNumbers()) {
    for (const c of s.cells.row(r)) {
      if (c.input.kind === "empty" && c.cached === null) continue;
      const cls = styles.classOf(c.xf);
      if (cls === undefined) continue;
      if ((cls.font.color ?? "000000") === (cls.fill ?? "FFFFFF")) out.push(c.at);
    }
  }
  return out;
}

function sheetFacts(s: SheetModel, styles: StyleTable): HiddenFact[] {
  const out: HiddenFact[] = [];
  if (s.state !== "visible")
    out.push({ kind: "hidden_sheet", sheet: s.name, state: s.state, cells: contentCells(s) });
  if (s.used !== null) {
    const rows = hiddenLines(s.rows, s.used.top, s.used.bottom);
    if (rows.length > 0)
      out.push({ kind: "hidden_lines", sheet: s.name, axis: "row", lines: rows });
    const cols = hiddenLines(s.cols, s.used.left, s.used.right);
    if (cols.length > 0)
      out.push({ kind: "hidden_lines", sheet: s.name, axis: "col", lines: cols });
  }
  const white = whiteText(s, styles);
  if (white.length > 0) out.push({ kind: "white_text", sheet: s.name, cells: white });
  return out;
}

export interface HiddenInput {
  readonly sheets: readonly SheetModel[];
  readonly styles: StyleTable;
  readonly names: readonly {
    readonly name: string;
    readonly hidden: boolean;
    readonly builtin: string | null;
  }[];
  readonly kept: readonly KeptPart[];
  /** An external link part's target: the workbook it reads. */
  readonly linkTarget: (link: KeptPart) => string | null;
}

export function hiddenFacts(input: HiddenInput): HiddenFact[] {
  const out = input.sheets.flatMap((s) => once(s, "hidden", [input.styles], () => sheetFacts(s, input.styles)));
  for (const n of input.names)
    if (n.hidden && n.builtin === null && !n.name.toLowerCase().startsWith("_xlnm."))
      out.push({ kind: "hidden_name", name: n.name });
  for (const k of input.kept) {
    if (k.kind === "external_link") {
      const target = input.linkTarget(k);
      if (target !== null) out.push({ kind: "external_link", target });
    }
    if (k.kind === "vba" && /vbaProject\.bin$/iu.test(k.part))
      out.push({ kind: "macros", part: k.part });
  }
  return out;
}
