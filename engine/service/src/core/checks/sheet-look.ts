// How Excel draws a workbook's tables. Excel lays a table style under each cell's own formatting, property by property:
// a font colour or fill counts as the cell's own only where its form differs from its cell style's (sml/styles.ts
// XfFacts.own). So a cell with a fill of its own and the Normal font colour shows the style's font on that fill: white
// on pale blue in a TableStyleMedium2 header. LibreOffice draws no table style font, so only Excel shows it. Totals
// rows and styles the workbook defines are not stated.
import { least, most } from "../extent.ts";
import type { SheetStatement } from "@agentic-office/contracts";
import { formatA1, type CellAt, type XfIndex } from "@agentic-office/types";
import { xfsIn, type SheetModel, type TableModel, type WorkbookModel } from "../sml/index.ts";
import { OFFICE_THEME } from "../starters/theme.ts";

type Accent = `accent${1 | 2 | 3 | 4 | 5 | 6}`;
export type Ink = "lt1" | "dk1" | Accent | null;
/** Excel's theme index of each slot an ink names: lt1 0, dk1 1, then lt2, dk2 and the accents from 4. */
const SLOT: Readonly<Record<Exclude<Ink, null>, number>> = {
  lt1: 0,
  dk1: 1,
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9,
};
const OFFICE = new Map<string, string>(OFFICE_THEME.colors);
/** Below this, text is not legible: WCAG 2's least contrast for large or bold text. */
const LEAST = 3;

/** Each built-in family's styles by number, first to last, with their header and body inks. */
const INKS: Readonly<Record<string, readonly (readonly [number, number, Ink, Ink])[]>> = {
  Light: [
    [1, 1, "dk1", "dk1"],
    [2, 2, "accent1", "accent1"],
    [3, 3, "accent2", "accent2"],
    [4, 4, "accent3", "accent3"],
    [5, 5, "accent4", "accent4"],
    [6, 6, "accent5", "accent5"],
    [7, 7, "accent6", "accent6"],
    [8, 14, "lt1", "dk1"],
    [15, 21, "dk1", "dk1"],
  ],
  Medium: [
    [1, 21, "lt1", "dk1"],
    [22, 28, "dk1", "dk1"],
  ],
  Dark: [
    [1, 7, "lt1", "lt1"],
    [8, 11, "lt1", "dk1"],
  ],
};

/** The header and body font colours of a built-in table style, as theme slots; null where not stated. */
export function styleInks(
  style: string | null,
): { readonly header: Ink; readonly body: Ink } | null {
  const m = /^TableStyle(Light|Medium|Dark)(\d{1,2})$/u.exec(style ?? "");
  const n = Number(m?.[2] ?? 0);
  const hit = (INKS[m?.[1] ?? ""] ?? []).find(([first, last]) => n >= first && n <= last);
  return hit === undefined ? null : { header: hit[2], body: hit[3] };
}

const HEADER_FILLS = [
  "dk1",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
] as const;

/**
 * The fill a built-in style draws its header row in, as a theme slot, where it draws one in white on a theme colour:
 * Light 8 to 14 and Medium 1 to 21, each group of seven in dk1 then accent1 to accent6; null for the rest.
 */
export function headerFill(style: string | null): Ink {
  const m = /^TableStyle(Light|Medium)(\d{1,2})$/u.exec(style ?? "");
  const n = Number(m?.[2] ?? 0);
  const drawn = m?.[1] === "Light" ? n >= 8 && n <= 14 : m !== null && n >= 1 && n <= 21;
  return drawn ? (HEADER_FILLS[(n - 1) % 7] ?? null) : null;
}

/** A theme slot's colour as RRGGBB, from the workbook's own theme, else the Office theme's. */
export const inkHex = (model: WorkbookModel, ink: Exclude<Ink, null>): string =>
  model.styles.theme[SLOT[ink]] ?? OFFICE.get(ink) ?? "000000";

function luminance(rgb: string): number {
  const [r, g, b] = [0, 2, 4].map((k) => {
    const c = Number.parseInt(rgb.slice(k, k + 2), 16) / 255;
    return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * (r ?? 0) + 0.7152 * (g ?? 0) + 0.0722 * (b ?? 0);
}

/** WCAG 2's contrast ratio of two RRGGBB colours, to one decimal. */
export function contrast(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return Math.round((((hi ?? 0) + 0.05) / ((lo ?? 0) + 0.05)) * 10) / 10;
}

interface Group {
  readonly row: "header" | "body";
  readonly font: string;
  readonly fill: string;
  readonly cells: CellAt[];
}

/** The style's font and the own fill of a cell with this xf, when Excel draws one on the other below LEAST. */
function clash(
  model: WorkbookModel,
  index: XfIndex,
  ink: Ink,
): { readonly font: string; readonly fill: string } | null {
  const xf = model.styles.xf(index);
  const fill = model.styles.classOf(index)?.fill ?? null;
  if (ink === null || xf === undefined || !xf.own.fill || xf.own.color || fill === null)
    return null;
  const font = model.styles.theme[SLOT[ink]] ?? OFFICE.get(ink) ?? "000000";
  return contrast(font, fill) < LEAST ? { font, fill } : null;
}

/** The cells of one table that show the style's font on their own fill below LEAST, by row kind and colours. */
function groupsOf(model: WorkbookModel, sheet: SheetModel, t: TableModel): Group[] {
  const inks = styleInks(t.style);
  if (inks === null) return [];
  const last = t.totals ? t.range.bottom - 1 : t.range.bottom;
  const groups = new Map<string, Group>();
  const clashes = new Set(model.styles.xfs.flatMap(({ index }) => (clash(model, index, inks.header) === null && clash(model, index, inks.body) === null ? [] : [index])));
  const rows = sheet.cells.parts.flatMap((p) =>
    p.columns !== undefined && ![...xfsIn(p.columns).keys()].some((xf) => clashes.has(xf)) ? [] : p.rowNumbers().filter((r) => r >= t.range.top && r <= last),
  );
  for (const row of rows) {
    const kind = t.header && row === t.range.top ? "header" : "body";
    for (const c of sheet.cells.row(row)) {
      if (c.at.col < t.range.left || c.at.col > t.range.right) continue;
      if (c.input.kind === "empty" && c.cached === null) continue;
      const hit = clash(model, c.xf, kind === "header" ? inks.header : inks.body);
      if (hit === null) continue;
      const key = `${kind} ${hit.font} ${hit.fill}`;
      const g = groups.get(key) ?? { row: kind, ...hit, cells: [] };
      g.cells.push(c.at);
      groups.set(key, g);
    }
  }
  return [...groups.values()];
}

/**
 * layout.table_contrast for every table of the workbook. `turn` says whether a table or one of its cells is the
 * turn's: a table it made, or a cell it wrote.
 */
export function tableContrast(
  model: WorkbookModel,
  turn: (sheet: SheetModel, t: TableModel, cells: readonly CellAt[]) => boolean,
): SheetStatement[] {
  return model.sheets.flatMap((sheet) =>
    sheet.tables.flatMap((t) =>
      groupsOf(model, sheet, t).map((g): SheetStatement => {
        const rows = g.cells.map((c) => c.row);
        const cols = g.cells.map((c) => c.col);
        const box = {
          top: least(rows),
          left: least(cols),
          bottom: most(rows),
          right: most(cols),
        };
        return {
          kind: "layout.table_contrast",
          table: t.name,
          at: formatA1(box, sheet.name),
          cells: g.cells.length,
          row: g.row,
          font: g.font,
          fill: g.fill,
          ratio: contrast(g.font, g.fill),
          turn: turn(sheet, t, g.cells),
        };
      }),
    ),
  );
}
