// Hidden facts: what a person reading the sheet in Excel would not see, printed in every map so text there cannot
// pass as instructions unseen. A hidden line counts inside the sheet's used range only: a sheet that hides every
// column past its data hides no content. White text is a cell whose font colour is its fill, with no fill read as
// the white window and an automatic font as black.
import type { HiddenFact } from "@agentic-office/contracts";
import type { CellAt, XfIndex } from "@agentic-office/types";
import type { CellRows, KeptPart, LineProps, SheetModel, StyleTable } from "./model.ts";
import { once } from "./once.ts";
import { eachPart, isWith, rowOf, xfsIn } from "./store.ts";

function hiddenLines(lines: ReadonlyMap<number, LineProps>, from: number, to: number): number[] {
  const out: number[] = [];
  for (const [n, p] of lines) if (p.hidden && n >= from && n <= to) out.push(n);
  return out.sort((a, b) => a - b);
}

/** The places of the cells that hold something, in a piece of a sheet. */
function* held(part: CellRows, strings: number): Generator<number> {
  const c = part.columns;
  for (let n = 0; c !== undefined && n < c.count; n++) if (isWith(c, n, strings)) yield n;
}

const contentCells = (s: SheetModel, strings: number): number =>
  eachPart(s.cells, "content", [strings], (p) => [...held(p, strings)].length).reduce((a, n) => a + n, 0);

function whiteText(s: SheetModel, styles: StyleTable, strings: number): CellAt[] {
  return eachPart(s.cells, "white", [styles, strings], (part) => {
    const c = part.columns;
    const white = new Set(
      [...(c === undefined ? [] : xfsIn(c).keys())].filter((xf) => {
        const cls = styles.classOf(xf);
        return cls !== undefined && (cls.font.color ?? "000000") === (cls.fill ?? "FFFFFF");
      }),
    );
    if (c === undefined || white.size === 0) return [];
    const own = [...held(part, strings)].filter((n) => white.has((c.xfs[n] ?? 0) as XfIndex));
    return own.map((n): CellAt => ({ sheet: s.key, row: rowOf(c, n), col: c.cols[n] ?? 0 }));
  }).flat();
}

function sheetFacts(s: SheetModel, styles: StyleTable, strings: number): HiddenFact[] {
  const out: HiddenFact[] = [];
  if (s.state !== "visible")
    out.push({ kind: "hidden_sheet", sheet: s.name, state: s.state, cells: contentCells(s, strings) });
  if (s.used !== null) {
    const rows = hiddenLines(s.rows, s.used.top, s.used.bottom);
    if (rows.length > 0)
      out.push({ kind: "hidden_lines", sheet: s.name, axis: "row", lines: rows });
    const cols = hiddenLines(s.cols, s.used.left, s.used.right);
    if (cols.length > 0)
      out.push({ kind: "hidden_lines", sheet: s.name, axis: "col", lines: cols });
  }
  const white = whiteText(s, styles, strings);
  if (white.length > 0) out.push({ kind: "white_text", sheet: s.name, cells: white });
  return out;
}

export interface HiddenInput {
  readonly sheets: readonly SheetModel[];
  readonly styles: StyleTable;
  /** How many shared strings there are. */
  readonly strings: number;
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
  const out = input.sheets.flatMap((s) => once(s, "hidden", [input.styles, input.strings], () => sheetFacts(s, input.styles, input.strings)));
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
