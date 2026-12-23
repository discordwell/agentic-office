// How a sheet prints in Excel, known without drawing it: pages across and down, the scale, and what lands where. The
// core estimates it (core/printing) from column widths, the paper, the margins and the set-up; a print set-up's
// receipt and doc.check's layout check say it in these words. Pages and scale are "about": Excel on Windows draws a
// column about 1/8 narrower than Excel on a Mac, the reference, and sets wrapped rows' heights itself.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import { opt } from "../schemas.ts";

export interface PrintPages {
  readonly sheet: string;
  readonly paper: string;
  readonly wide: number;
  readonly tall: number;
  /** Percent. */
  readonly scale: number;
  /**
   * A sheet one page wide that prints more pages down where columns print narrower, as in Excel for Windows and
   * LibreOffice: tall and scale are theirs, and this Excel for Mac's.
   */
  readonly mac?: { readonly tall: number; readonly scale: number };
  /** The columns of each page across, "A:D". */
  readonly columns: readonly string[];
  /** Those of Excel for Windows, whose columns print narrower, where its pages end at others. */
  readonly windows?: readonly string[];
  /** At a scale below FAINT, the columns that take half the width: "E and F are 56 and 108 wide", "B is 190 wide". */
  readonly widest: string | null;
  /** Text that runs past the last value and sets the width: "A23's text runs to column V". */
  readonly spill: string | null;
  /**
   * That text as lines that keep within the sheet's other columns, where they fit in empty rows below it, with how the
   * sheet then prints: "written as lines of at most 46 characters, one a cell in A8 to A12, it keeps within columns A
   * to D, so the sheet prints one page across at about 100%"; absent where none is given.
   */
  readonly split?: string;
  /**
   * Each chart on more than one page across, "chart 1 at H5:Q25 on pages 2 and 3 across", or cut by a page's end,
   * "chart 1 at D39:I58 cut across pages 1 and 2 down".
   */
  readonly charts: readonly string[];
  /** The rows alone on the last page down, 3 or fewer: "row 49". */
  readonly lastRows: string | null;
  /** Rows repeat atop every page. */
  readonly titles: boolean;
  /** The columns repeated at the left of every page across, "A" or "A:B"; absent when none repeat. */
  readonly left?: string;
  /**
   * Pages at the end whose rows show nothing, such as formulas that give "": "page 3 of 3 down prints nothing: rows
   * 120 to 163 show nothing"; absent when the last page shows something.
   */
  readonly blank?: string;
  /** The rows of those pages, first to last, which a deletion takes out of print; absent as `blank` is. */
  readonly blankRows?: { readonly first: number; readonly last: number };
}

/** Below this scale, 11-point text prints under 6.6 points. */
export const FAINT = 60;

export const PrintPagesSchema: Schema<PrintPages> = z.strictObject({
  sheet: z.string(),
  paper: z.string(),
  wide: z.number().int().min(1),
  tall: z.number().int().min(1),
  scale: z.number().int().min(10).max(400),
  mac: opt(
    z.strictObject({ tall: z.number().int().min(1), scale: z.number().int().min(10).max(400) }),
  ),
  columns: z.array(z.string()),
  windows: opt(z.array(z.string())),
  widest: z.nullable(z.string()),
  spill: z.nullable(z.string()),
  split: opt(z.string()),
  charts: z.array(z.string()),
  lastRows: z.nullable(z.string()),
  titles: z.boolean(),
  left: opt(z.string()),
  blank: opt(z.string()),
  blankRows: opt(z.strictObject({ first: z.number(), last: z.number() })),
});

/** Whether the pages after the first across show what their rows are: a column repeats at their left. */
function leftText(p: PrintPages): string[] {
  if (p.wide === 1) return [];
  if (p.left !== undefined)
    return [
      `${p.left.includes(":") ? `columns ${p.left} repeat` : `column ${p.left} repeats`} at the left of each page`,
    ];
  return [
    `no column repeats at the left of ${p.wide > 2 ? `pages 2 to ${p.wide}` : "page 2"} across`,
  ];
}

/** "prints about 3 pages wide and 1 tall at 100% on Letter: columns A:D | E:K | L:Q; chart 1 at... across". */
export function printPagesText(p: PrintPages): string {
  const wide = p.wide === 1 ? "1 page" : `${p.wide} pages`;
  const cols = p.wide === 1 ? "" : `: columns ${p.columns.join(" | ")}`;
  const mac =
    p.mac === undefined ? "" : ` (Excel for Mac: ${p.mac.tall} tall at about ${p.mac.scale}%)`;
  return [
    `prints about ${wide} wide and ${p.tall} tall at about ${p.scale}% on ${p.paper}${mac}${cols}`,
    ...leftText(p),
    ...(p.windows === undefined
      ? []
      : [`in Excel for Windows ${p.windows.length === 1 ? "all on 1 page across" : `columns ${p.windows.join(" | ")}`}`]),
    ...(p.widest === null
      ? []
      : [`${p.widest.includes(" and ") ? "columns" : "column"} ${p.widest}`]),
    ...(p.spill === null
      ? []
      : [`${p.spill} and sets the printed width${p.split === undefined ? "" : `: ${p.split}`}`]),
    ...p.charts,
    ...(p.lastRows === null
      ? []
      : [
          `${p.lastRows} alone on the last page${p.titles ? "" : ", with no row repeated atop it"}`,
        ]),
    ...(p.blank === undefined ? [] : [p.blank]),
  ].join("; ");
}

/** What a reader would want to know: more than one page across, faint print, text setting the width, a chart cut
 * across pages, rows alone on the last page, or pages that show nothing. */
export const printWorthSaying = (p: PrintPages): boolean =>
  p.wide > 1 ||
  p.scale < FAINT ||
  p.spill !== null ||
  p.charts.length > 0 ||
  p.lastRows !== null ||
  p.blank !== undefined;
