// A workbook's format.md: per sheet, its column widths on one line, the row heights set by hand on another, its tables a line each, `A1:D9: table Fares`, then
// its cells' looks, a range a line with the look in words, `A4:H4: bold · color FFFFFF · fill 1F4E78 · border`. Whole
// columns and rows with a look of their own read `B:C: italic` and `4:4: bold`, and a cell with its line's look is
// left out, as are cells of the workbook's default look but under such a line, where Excel draws them plain: those
// read `B5: plain`. A save writes a changed or added line as a sheet.format target.
import { most } from "../../core/extent.ts";
import {
  columnLetters,
  formatA1,
  MAX_COLS,
  MAX_ROWS,
  type Area,
  type XfIndex,
} from "@agentic-office/types";
import type { Columns, SheetModel, StyleClass, StyleTable, WorkbookModel } from "../../core/sml/index.ts";
import { borderWords } from "./borders.ts";
import { heightsOf } from "./height-line.ts";
import { manyLines, type ManyRules } from "./many-rules.ts";
import { ruleGroups } from "./rule-groups.ts";
import { ruleText, sheetRules, type RuleLine } from "./rules.ts";

export interface LookLine {
  readonly sheet: string;
  readonly key: string;
  readonly line: number;
  /** "widths", "heights", or the range. */
  readonly range: string;
  readonly words: readonly string[];
}

export interface LooksLayout {
  readonly text: string;
  /** By "<sheet>!<range>", "<sheet>!widths" and "<sheet>!heights". */
  readonly lines: ReadonlyMap<string, LookLine>;
  /** The conditional formats and validations, a line each but for those `many` holds. */
  readonly rules: readonly RuleLine[];
  /** The lines that each stand for many conditional formats of one pattern. */
  readonly many: readonly ManyRules[];
}

/** Look lines a sheet shows; past this many the rest are counted. */
const MOST = 150;

/** The look of a cell of the workbook's default look under a whole column or row with a look of its own. */
export const PLAIN = "plain";

export const HEAD: readonly string[] = [
  "# The look of each sheet's cells, a range a line. Change a line's words, or add a line, to give a range a look:",
  "# number <format code>, as `number $#,##0_);($#,##0)` for losses in brackets · size 16 · font Georgia · bold · italic · underlined · struck through · color RRGGBB · fill RRGGBB · align left|center|right · vertical top|center · rotate 90 (reads upward) · indent 1 · wrap · border, top border or bottom border, thin and black or as `top border medium RRGGBB` (thick, double); plain (none of them, under a whole column's or row's look), or like B5 (B5's look, and its number format if it has one; like Sheet2!B5 for another sheet's cell).",
  "# `widths: A 24 · B:D 12 · E fit` sets columns' widths in characters, or fits them to their cells; `heights: 1 30 · 5:8 22` rows' in points, `4 fit` as tall as its text; `C:C: hidden` hides whole columns or rows; `table` (or `table Name`) makes the range an Excel table, `merged` one cell, and `filter` puts filter buttons on it.",
  "# A `border` alone is copied from a cell that has one, where one has it; an indent aligns left a cell aligned to neither side. A line that adds a word changes nothing else of its cells.",
  "# `conditional Q2:Q412: …` and `validation B2:B40: …` are rules: change the range to move one, add ranges to grow it, remove its line to remove it, and change its words, a list's choices or the range in its `(from …)` to change what it does. A new colour rule: `conditional B2:B9: red when B2<TODAY()`, its test written for the first cell; or `green when value = \"Paid\"`, `yellow when text contains \"late\"`, `fill RRGGBB, bold when top 3`, `duplicate values`, `colour scale`, `data bar`. Where two hold, the upper line's colour shows. A new list: `validation B2:B40: takes one of: Yes, No` or `(from D2:D9)`.",
];

/** The class's look in words, against the workbook's default font; `border`: its cells' border in words. */
export function wordsOfClass(
  c: StyleClass,
  base: StyleClass | undefined,
  border: readonly string[] = c.border ? ["border"] : [],
): string[] {
  const f = c.font;
  const h = c.align.horizontal;
  return [
    ...(c.numberFormat.code === "General" ? [] : [`number ${c.numberFormat.code}`]),
    ...(f.bold ? ["bold"] : []),
    ...(f.italic ? ["italic"] : []),
    ...(f.underline === null ? [] : ["underlined"]),
    ...(f.strike ? ["struck through"] : []),
    ...(f.color === null || f.color === "000000" ? [] : [`color ${f.color}`]),
    ...(c.fill === null ? [] : [`fill ${c.fill}`]),
    ...border,
    ...(h === null || h === "general" ? [] : [`align ${h}`]),
    ...(/^(?:top|center)$/u.test(c.align.vertical ?? "") ? [`vertical ${c.align.vertical}`] : []),
    ...(c.align.rotation === 0 || c.align.rotation > 180 ? [] : [`rotate ${c.align.rotation > 90 ? 90 - c.align.rotation : c.align.rotation}`]),
    ...(c.align.wrap ? ["wrap"] : []),
    ...(c.align.indent > 0 ? [`indent ${c.align.indent}`] : []),
    ...(base !== undefined && f.size !== base.font.size ? [`size ${f.size}`] : []),
    ...(base !== undefined && f.name !== base.font.name ? [`font ${f.name}`] : []),
  ];
}

/** A cell's look: its words, and an id that cells of one look share. */
export interface CellLook {
  readonly id: string;
  readonly words: readonly string[];
}

const LOOKS = new WeakMap<StyleTable, Map<number, CellLook>>();

/** The look of a cell style index: its class's, with its border by side, which a class tells only as one or none. */
export function lookOf(styles: StyleTable, xf: XfIndex): CellLook | undefined {
  const known = LOOKS.get(styles) ?? new Map<number, CellLook>();
  LOOKS.set(styles, known);
  const hit = known.get(xf);
  const c = hit === undefined ? styles.classOf(xf) : undefined;
  if (hit !== undefined || c === undefined) return hit;
  const x = styles.xf(xf);
  const border = x === undefined ? [] : borderWords(x.sides, c.border);
  const look = {
    id: `${String(c.id)}|${border.join("|")}`,
    words: wordsOfClass(c, styles.classOf(0 as XfIndex), border),
  };
  known.set(xf, look);
  return look;
}

interface Block {
  readonly id: string;
  readonly words: readonly string[];
  area: Area;
}

/** Whole columns, then whole rows, with a look of their own but the default's: neighbours of one look joined. */
function wholeLines(sheet: SheetModel, model: WorkbookModel): Block[] {
  const plain = lookOf(model.styles, 0 as XfIndex)?.id;
  const out: Block[] = [];
  for (const axis of ["cols", "rows"] as const) {
    const lines = [...(axis === "cols" ? sheet.cols : sheet.rows)].toSorted((a, b) => a[0] - b[0]);
    let last: Block | undefined;
    for (const [n, p] of lines) {
      const look = p.xf === null ? undefined : lookOf(model.styles, p.xf);
      if (look === undefined || look.id === plain) continue;
      const { id, words } = look;
      const at = axis === "cols" ? last?.area.right : last?.area.bottom;
      if (last?.id === id && at === n - 1) {
        last.area = axis === "cols" ? { ...last.area, right: n } : { ...last.area, bottom: n };
        continue;
      }
      last =
        axis === "cols"
          ? { id, words, area: { top: 1, left: n, bottom: MAX_ROWS, right: n } }
          : { id, words, area: { top: n, left: 1, bottom: n, right: MAX_COLS } };
      out.push(last);
    }
  }
  return out;
}

/** The rows of a sheet's cells, each with whether it has the cells, the looks and the line's own look of the one before it. */
function* rowsByLook(sheet: SheetModel): Generator<readonly [row: number, isAsAbove: boolean]> {
  let above: { readonly c: Columns; readonly k: number } | null = null;
  const xfOf = (row: number): number | null => sheet.rows.get(row)?.xf ?? null;
  for (const p of sheet.cells.parts) {
    const { columns: c } = p;
    if (c === undefined) {
      above = null;
      for (const row of p.rowNumbers()) yield [row, false];
      continue;
    }
    for (let k = 0; k < c.rows.length; k++) {
      const row = c.rows[k] ?? 0;
      yield [row, above !== null && looksAlike(above.c, above.k, c, k) && xfOf(above.c.rows[above.k] ?? 0) === xfOf(row)];
      above = { c, k };
    }
  }
}
function looksAlike(a: Columns, k: number, b: Columns, m: number): boolean {
  const [from, to, by] = [a.first[k] ?? 0, a.first[k + 1] ?? 0, (b.first[m] ?? 0) - (a.first[k] ?? 0)];
  if ((b.first[m + 1] ?? 0) - by !== to) return false;
  for (let n = from; n < to; n++) if (a.cols[n] !== b.cols[n + by] || a.xfs[n] !== b.xfs[n + by]) return false;
  return true;
}

/**
 * The cells of each class but their line's, as rectangles: runs along each row, joined down where they match. A cell's
 * line is its row when the row has a look of its own, else its column, as Excel draws them; a cell of the default
 * look under no such line has none.
 */
function rectangles(sheet: SheetModel, model: WorkbookModel): Block[] {
  const plain = lookOf(model.styles, 0 as XfIndex)?.id;
  const lineOf = (row: number, col: number): string | undefined => {
    const xf = sheet.rows.get(row)?.xf ?? sheet.cols.get(col)?.xf ?? null;
    return xf === null ? undefined : lookOf(model.styles, xf)?.id;
  };
  const done: Block[] = [];
  let open = new Map<string, Block>();
  /** The row looked at last, down to which every open one reaches. */
  let through = 0;
  const reaching = (): Block[] => [...open.values()].map((b) => ({ ...b, area: { ...b.area, bottom: through } }));
  for (const [row, isAsAbove] of rowsByLook(sheet)) {
    if (isAsAbove && through === row - 1) {
      through = row;
      continue;
    }
    const runs: Block[] = [];
    for (const c of sheet.cells.row(row)) {
      const [look, line] = [lookOf(model.styles, c.xf), lineOf(row, c.at.col)];
      const id = look?.id;
      if (look === undefined || id === undefined || id === line || (id === plain && line === undefined)) continue;
      const last = runs.at(-1);
      if (last?.id === id && last.area.right === c.at.col - 1)
        last.area = { ...last.area, right: c.at.col };
      else {
        const area = { top: row, left: c.at.col, bottom: row, right: c.at.col };
        runs.push({ id, words: look.words, area });
      }
    }
    const next = new Map<string, Block>();
    for (const r of runs) {
      const key = `${r.id}|${r.area.left}|${r.area.right}`;
      const above = open.get(key);
      if (above !== undefined && through === row - 1) {
        open.delete(key);
        next.set(key, { ...r, area: { ...above.area, bottom: row } });
      } else next.set(key, r);
    }
    for (const b of reaching()) done.push(b);
    [open, through] = [next, row];
  }
  return [...done, ...reaching()];
}

/**
 * "A 24 · B:D 12": each column with a width of its own, equal neighbours joined. A column at the sheet's default
 * width has none, as Excel writes on a column given only a look.
 */
export function widthsOf(sheet: SheetModel): string[] {
  const out: { from: number; to: number; size: number }[] = [];
  for (const [col, p] of [...sheet.cols].toSorted((a, b) => a[0] - b[0])) {
    if (p.size === null || p.size === sheet.defaultWidth) continue;
    const size = Math.round(p.size * 100) / 100;
    const last = out.at(-1);
    if (last?.size === size && last.to === col - 1) last.to = col;
    else out.push({ from: col, to: col, size });
  }
  return out.map((w) =>
    w.from === w.to
      ? `${columnLetters(w.from)} ${w.size}`
      : `${columnLetters(w.from)}:${columnLetters(w.to)} ${w.size}`,
  );
}

/** A line of a sheet's rules, with the lines under it that say what it does, and the rules it stands for. */
interface RuleLines {
  readonly texts: readonly string[];
  readonly rules: readonly Omit<RuleLine, "line">[];
}

/** A sheet's rules as format.md has them: its conditional formats, then its validations. */
function rulesIn(model: WorkbookModel, sheet: SheetModel): RuleLines[] {
  const held = sheetRules(model, sheet);
  return [
    ...ruleGroups(held.filter((r) => r.kind === "conditional")).map((g) => ({ texts: g.length === 1 ? g.map(ruleText) : manyLines(g), rules: g })),
    ...held.filter((x) => x.kind === "validation").map((r) => ({ texts: [ruleText(r)], rules: [r] })),
  ];
}

/** Each line of rules of the book, or of some of its sheets: its sheet, its words and the cells it is about. */
export const rulesOf = (model: WorkbookModel, sheets: readonly SheetModel[] = model.sheets): { readonly sheet: string; readonly text: string; readonly areas: readonly Area[] }[] =>
  sheets.flatMap((sheet) =>
    sheet.kind === "worksheet"
      ? rulesIn(model, sheet).map(({ texts, rules }) => ({ sheet: sheet.name, text: texts[0] ?? "", areas: rules.flatMap((r) => r.areas) }))
      : [],
  );

/** `sheets`: those whose looks are asked for. */
export function looksLayout(model: WorkbookModel, sheets: readonly SheetModel[] = model.sheets): LooksLayout {
  const lines: string[] = [...HEAD];
  const entries: LookLine[] = [];
  const rules: RuleLine[] = [];
  const many: ManyRules[] = [];
  const base = lookOf(model.styles, 0 as XfIndex)?.id;
  for (const sheet of sheets) {
    if (sheet.kind !== "worksheet") continue;
    lines.push(`## ${sheet.name}`);
    for (const { texts, rules: own } of rulesIn(model, sheet)) {
      const line = lines.push(...texts) - texts.length + 1;
      rules.push(...own.map((r) => ({ ...r, line })));
      if (own.length > 1) many.push({ sheet: sheet.name, line, text: texts[0] ?? "", rules: rules.slice(-own.length) });
    }
    const widths = widthsOf(sheet);
    if (widths.length > 0) {
      lines.push(`widths: ${widths.join(" · ")}`);
      entries.push({
        sheet: sheet.name,
        key: `${sheet.name}!widths`,
        line: lines.length,
        range: "widths",
        words: widths,
      });
    }
    const heights = heightsOf(sheet);
    if (heights.words.length > 0) {
      lines.push(`heights: ${heights.words.join(" · ")}`);
      const at = { sheet: sheet.name, key: `${sheet.name}!heights`, line: lines.length };
      entries.push({ ...at, range: "heights", words: heights.words });
      if (heights.more > 0) lines.push(`# and ${heights.more} more rows have a height set by hand`);
    }
    const line = (range: string, words: string[]): void => {
      if (words.length === 0) return;
      lines.push(`${range}: ${words.join(" · ")}`);
      entries.push({
        sheet: sheet.name,
        key: `${sheet.name}!${range}`,
        line: lines.length,
        range,
        words,
      });
    };
    const wordsOf = (r: Block): string[] => (r.id === base ? [PLAIN] : [...r.words]);
    const all = [...wholeLines(sheet, model), ...rectangles(sheet, model)];
    // A table's line takes the look of cells over exactly its range, so a range keys one line.
    const tables = new Map(sheet.tables.map((t) => [formatA1(t.range, null), t.name] as const));
    for (const [range, name] of tables) {
      const look = all.find((r) => formatA1(r.area, null) === range);
      line(range, [...(look === undefined ? [] : wordsOf(look)), `table ${name}`]);
    }
    const rects = all
      .filter((r) => !tables.has(formatA1(r.area, null)))
      .toSorted((a, b) => a.area.top - b.area.top || a.area.left - b.area.left);
    // Past MOST, the first and the last halves show and the middle is counted: rows a save adds at a sheet's end
    // keep their lines, so a search for the new rows' look finds them.
    const half = MOST / 2;
    const folded = rects.length > MOST ? rects.slice(half, rects.length - half) : [];
    const shown = (r: Block): void => line(formatA1(r.area, null), wordsOf(r));
    for (const r of folded.length === 0 ? rects : rects.slice(0, half)) shown(r);
    if (folded.length > 0) {
      const [a, z] = [folded[0]?.area.top ?? 0, most(folded.map((r) => r.area.bottom))];
      lines.push(
        `# and ${folded.length} more ranges with a look of their own in rows ${a} to ${z}`,
      );
      for (const r of rects.slice(rects.length - half)) shown(r);
    }
  }
  return {
    text: `${lines.join("\n")}\n`,
    lines: new Map(entries.map((e) => [e.key, e] as const)),
    rules,
    many,
  };
}
