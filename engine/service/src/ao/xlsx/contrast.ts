// The receipt's ⚑ for text a save styled that Excel draws too faint to read: each cell a look line gave its colour or
// fill, and the header row of each table the save made, in the font and fill Excel draws it in (its own where it has
// them, else its table style's, else its font's colour on white), from the file's own theme, where their contrast is
// below 4.5 to 1.
import { least, most } from "../../core/extent.ts";
import { contrast, headerFill, inkHex, styleInks } from "../../core/checks/sheet-look.ts";
import type { CellModel, SheetModel, TableModel, WorkbookModel } from "../../core/sml/index.ts";
import type { FormatTargetInput } from "@agentic-office/contracts";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { shownText } from "./text.ts";

/** WCAG 2's least contrast for text of normal size. */
const READS = 4.5;

const inside = (t: TableModel, row: number, col: number): boolean =>
  row >= t.range.top && row <= t.range.bottom && col >= t.range.left && col <= t.range.right;

/**
 * The font and fill Excel draws a cell's text in; null where it draws a table style's fill this does not hold (a body
 * row on its style's own banding, under a white font).
 */
function drawn(
  model: WorkbookModel,
  sheet: SheetModel,
  c: CellModel,
): { readonly font: string; readonly fill: string } | null {
  const xf = model.styles.xf(c.xf);
  const cls = model.styles.classOf(c.xf);
  const t = sheet.tables.find((x) => inside(x, c.at.row, c.at.col));
  const head = t !== undefined && t.header && c.at.row === t.range.top;
  const inks = t === undefined ? null : styleInks(t.style);
  const styleFont = inks === null ? null : head ? inks.header : inks.body;
  const font =
    xf?.own.color === true || styleFont === null
      ? (cls?.font.color ?? inkHex(model, "dk1"))
      : inkHex(model, styleFont);
  if (xf?.own.fill === true) return { font, fill: cls?.fill ?? "FFFFFF" };
  const styleFill = head ? headerFill(t?.style ?? null) : null;
  if (styleFill !== null) return { font, fill: inkHex(model, styleFill) };
  if (t !== undefined && !head && styleFont === "lt1") return null;
  return { font, fill: cls?.fill ?? "FFFFFF" };
}

/** Whether a look sets what Excel draws text in: its colour, its fill, a cell's look or a style, or a table. */
const inks = (t: FormatTargetInput): boolean =>
  t.color !== undefined ||
  t.fill !== undefined ||
  t.like !== undefined ||
  t.style !== undefined ||
  t.table !== undefined;

/**
 * The cells the save gave the ink they show text in: each look line's range that sets it, and each new table's header
 * row. A width, bold or a number format leaves the ink as it was, and a faint one is no fault of the save; nor is one
 * a cell takes from the sheet's own cells, as a new row's from the row above or a state's from a row that says it, a
 * line of format.md that types that state's look too (hadLook).
 */
function styledCells(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
): Map<SheetModel, CellModel[]> {
  const out = new Map<SheetModel, Map<string, CellModel>>();
  const take = (sheet: SheetModel, top: number, left: number, bottom: number, right: number) => {
    const m = out.get(sheet) ?? new Map<string, CellModel>();
    for (let row = top; row <= bottom; row++)
      for (const c of sheet.cells.row(row))
        if (
          c.at.col >= left &&
          c.at.col <= right &&
          (c.input.kind !== "empty" || c.cached !== null)
        )
          m.set(`${row},${c.at.col}`, c);
    out.set(sheet, m);
  };
  for (const e of edits) {
    if (e.kind !== "look" || e.from.file !== "format.md" || e.from.after === "" || !inks(e.target)) continue;
    const sheet = after.sheets.find((s) => s.name === e.sheet);
    const p = parseA1(e.target.range);
    if (sheet === undefined || !p.ok) continue;
    take(
      sheet,
      p.range.top,
      p.range.left,
      Math.min(p.range.bottom, sheet.used?.bottom ?? 0),
      p.range.right,
    );
  }
  const had = new Set(before.sheets.flatMap((s) => s.tables.map((t) => t.name.toLowerCase())));
  for (const s of after.sheets)
    for (const t of s.tables)
      if (t.header && !had.has(t.name.toLowerCase()))
        take(s, t.range.top, t.range.left, t.range.top, t.range.right);
  return new Map([...out].map(([s, m]) => [s, [...m.values()]]));
}

/** Cells of one sheet that Excel draws in one faint font and fill. */
export interface Faint {
  readonly sheet: SheetModel;
  readonly cells: readonly CellModel[];
  readonly font: string;
  readonly fill: string;
  /** Their contrast, to 1. */
  readonly ratio: number;
}

/** The cells among `cells` whose text Excel draws under `least` to 1, those of one font and fill together. */
export function faintAmong(after: WorkbookModel, sheet: SheetModel, cells: readonly CellModel[], least: number): Faint[] {
  const groups = new Map<string, { font: string; fill: string; cells: CellModel[] }>();
  for (const c of cells) {
    const d = drawn(after, sheet, c);
    if (d === null || contrast(d.font, d.fill) >= least) continue;
    const key = `${d.font} ${d.fill}`;
    const group = groups.get(key);
    if (group === undefined) groups.set(key, { ...d, cells: [c] });
    else group.cells.push(c);
  }
  return [...groups.values()].map((g) => ({ ...g, sheet, ratio: contrast(g.font, g.fill) }));
}

/** Whether the sheet drew a cell of these words in this font and fill before the save: a state's look, typed again. */
function hadLook(before: WorkbookModel, { sheet, font, fill }: Faint, words: string): boolean {
  const was = before.sheets.find((s) => s.key === sheet.key);
  return (was?.cells.rowNumbers() ?? []).some((row) =>
    was?.cells.row(row).some((c) => {
      if (shownText(c, before) !== words) return false;
      const d = drawn(before, was, c);
      return d?.font === font && d.fill === fill;
    }),
  );
}

/** The cells the save styled that Excel draws in a font and fill under `least` to 1, but in a look their words had. */
export function faintStyled(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
  least: number = READS,
): Faint[] {
  const faint = [...styledCells(before, after, edits)].flatMap(([sheet, cells]) => faintAmong(after, sheet, cells, least));
  return faint.flatMap((f): Faint[] => {
    const words = Map.groupBy(f.cells, (c) => shownText(c, after));
    const cells = [...words].flatMap(([text, those]) => (hadLook(before, f, text) ? [] : those));
    return cells.length === 0 ? [] : [{ ...f, cells }];
  });
}

/** The box around cells, "Sheet1!B2:D2". */
export function boxAt(sheet: SheetModel, cells: readonly CellModel[]): string {
  const rows = cells.map((c) => c.at.row);
  const cols = cells.map((c) => c.at.col);
  const box = { top: least(rows), left: least(cols), bottom: most(rows), right: most(cols) };
  return formatA1(box, sheet.name);
}

/** The receipt's ⚑ line for cells that Excel draws in one faint font and fill. */
export function faintLine({ sheet, cells, font, fill, ratio }: Faint): string {
  const what = cells.length === 1 ? "its text" : `the text of its ${cells.length} cells`;
  return `⚑ ${boxAt(sheet, cells)}: Excel draws ${what} in ${font} on ${fill}, contrast ${ratio} to 1, under ${READS}: give them a font colour or fill of their own that reads, or another table style`;
}

/** That line for each run of cells the save styled on one sheet. */
export const faintLines = (before: WorkbookModel, after: WorkbookModel, edits: readonly SheetEdit[]): string[] =>
  faintStyled(before, after, edits).map(faintLine);
