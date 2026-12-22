// Headings that stand at the left of their columns over figures that stand at the right, as text and numbers do where
// no line aligns them. On a sheet a save makes the save sets them right; on a sheet that held cells, where the headings
// over its figures stand right already, the receipt says the line for a new one that does not. A heading with a filter
// button stays, as the button would cover the end of its words.
import { cellNeed, columnWidth, cutOf, edgeOf, isFilled, regionsOf, valueOf } from "../../core/regions/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { setInColumns, type SetIn } from "./set-in.ts";

/** The headings of one sheet to set right. */
export interface Headings {
  /** The cells, a run of columns side by side as one range. */
  readonly areas: readonly Area[];
  /** The width of each column whose heading runs over the empty cells right of it, which it cannot once it is set right. */
  readonly widths: readonly { readonly col: number; readonly width: number }[];
}

const covers = (a: Area, row: number, col: number): boolean =>
  row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** Whether most of a column's values under its headings stand at the right. */
function figures(model: WorkbookModel, sheet: SheetModel, r: Region, col: number): boolean {
  let [right, all] = [0, 0];
  for (let row = r.data.first; row <= r.range.bottom; row++) {
    const c = sheet.cells.get(row, col);
    if (c === undefined || !isFilled(c)) continue;
    all++;
    if (edgeOf(c, model) === "right") right++;
  }
  return right * 2 > all;
}

/** Whether a heading stands over more columns than its own: merged, or above others with the cell right of it empty. */
function headsMore(sheet: SheetModel, r: Region, { at }: CellModel): boolean {
  if (sheet.merges.some((m) => covers(m, at.row, at.col))) return true;
  const next = sheet.cells.get(at.row, at.col + 1);
  return at.row < r.data.first - 1 && at.col < r.range.right && (next === undefined || !isFilled(next));
}

/** The headings over figures, by the edge they stand at; those a line sets to the left are their author's. */
function headingsOver(model: WorkbookModel, sheet: SheetModel): { left: CellModel[]; right: CellModel[] } {
  const out: { left: CellModel[]; right: CellModel[] } = { left: [], right: [] };
  if (sheet.kind !== "worksheet") return out;
  for (const r of regionsOf(sheet, model)) {
    if (r.headerRow === null) continue;
    for (let col = r.range.left; col <= r.range.right; col++) {
      if (!figures(model, sheet, r, col)) continue;
      for (let row = r.range.top; row < r.data.first; row++) {
        const c = sheet.cells.get(row, col);
        const edge = c === undefined || valueOf(c)?.kind !== "text" ? null : edgeOf(c, model);
        if (c === undefined || edge === null || headsMore(sheet, r, c)) continue;
        if (edge === "right") out.right.push(c);
        else if ((model.styles.classOf(c.xf)?.align.horizontal ?? "general") === "general") out.left.push(c);
      }
    }
  }
  return out;
}

const buttoned = (sheet: SheetModel, { at }: CellModel): boolean =>
  (sheet.autoFilter !== null && at.row === sheet.autoFilter.top && covers(sheet.autoFilter, at.row, at.col)) ||
  sheet.tables.some((t) => t.header && at.row === t.range.top && covers(t.range, at.row, at.col));

/**
 * The headings of a sheet that stand at the left over figures, `set` being its columns of words set in. One stays where
 * the heading right of it would then begin where it ends.
 */
export function leftHeadings(model: WorkbookModel, sheet: SheetModel, set: readonly SetIn[] = []): Headings {
  const { left } = headingsOver(model, sheet);
  const moved = left.filter((c) => !buttoned(sheet, c));
  const goes = new Set(moved.map((c) => `${c.at.row} ${c.at.col}`));
  const met = ({ at }: CellModel): boolean => {
    const next = sheet.cells.get(at.row, at.col + 1);
    if (next === undefined || edgeOf(next, model) !== "left" || goes.has(`${at.row} ${at.col + 1}`)) return false;
    return !set.some((t) => t.areas.some((a) => covers(a, at.row, at.col + 1)));
  };
  const cells = moved.filter((c) => !met(c)).toSorted((a, b) => a.at.row - b.at.row || a.at.col - b.at.col);
  const areas: Area[] = [];
  for (const { at } of cells) {
    const last = areas.at(-1);
    if (last?.top === at.row && last.right === at.col - 1) areas[areas.length - 1] = { ...last, right: at.col };
    else areas.push({ top: at.row, bottom: at.row, left: at.col, right: at.col });
  }
  const widths = new Map<number, number>();
  for (const c of cells) {
    const n = cellNeed(model, sheet, c);
    if (n === null || n.least <= columnWidth(sheet, c.at.col) || cutOf(model, sheet, c) !== null) continue;
    widths.set(c.at.col, Math.max(widths.get(c.at.col) ?? 0, Math.ceil(n.need)));
  }
  return { areas, widths: [...widths].map(([col, width]) => ({ col, width })) };
}

type Look = Extract<SheetEdit, { kind: "look" }>;

/** The looks that set the headings of a sheet the save made right, which no line of format.md asks for. */
export function headingEdits(sheet: string, { areas, widths }: Headings): Look[] {
  const from = { file: "format.md", lines: [], before: "", after: "align right" };
  const look = (target: Look["target"]): Look => ({ kind: "look", sheet, target, from });
  return [
    ...areas.map((a) => look({ range: formatA1(a, null), align: "right" })),
    ...widths.map(({ col, width }) => look({ range: `${columnLetters(col)}1:${columnLetters(col)}1`, width })),
  ];
}

/** The headings a sheet's ranges take, each with its sheet's name. */
export const headingRanges = (sheet: string, { areas }: Headings): string[] =>
  areas.map((a) => `${quoteSheet(sheet)}!${formatA1(a, null)}`);

/** Ranges the receipt names; past this many the rest are counted. */
const NAMED = 4;

/** The receipt's line of the headings a save set right on the sheets it made. */
export function headingsSaid(ranges: readonly string[]): string {
  const more = ranges.length > NAMED ? ` and ${ranges.length - NAMED} more` : "";
  return `${ranges.slice(0, NAMED).join(", ")}${more}, headings over figures, set right as the figures are, \`align right\` in format.md`;
}

/**
 * The headings that stand at the left over figures since this save, on sheets that held cells before it and whose
 * other headings over figures all stand at the right, each sheet with the line that sets them right.
 */
export function leftHeadingsSaid(before: WorkbookModel, after: WorkbookModel, written: readonly SheetEdit[]): string[] {
  const wrote = new Set(written.flatMap((e) => ("sheet" in e ? [e.sheet] : [])));
  return before.sheets.flatMap((was) => {
    const now = after.sheets.find((s) => s.key === was.key);
    if (now === undefined || !wrote.has(was.name) || was.cells.count === 0) return [];
    const had = headingsOver(before, was);
    if (had.right.length === 0 || had.left.length > 0) return [];
    const { areas } = leftHeadings(after, now, setInColumns(after, now));
    if (areas.length === 0) return [];
    const at = areas.map((a) => formatA1(a, null));
    const stood = had.right.some((c) => areas.some((a) => covers(a, c.at.row, c.at.col)));
    const why = stood ? "and stood at the right before this save" : "where the sheet's other headings over figures stand at the right";
    return [
      `${quoteSheet(now.name)} ${at.join(", ")} ${at.length === 1 && !at[0]?.includes(":") ? "stands" : "stand"} at the left over figures, ${why}: write ${at.map((x) => `\`${x}: align right\``).join(", ")} under ## ${now.name} in format.md`,
    ];
  });
}
