// A composed op's table or chart part: a comparison table, one column or row emphasised with a badge on its first
// cell, or a native chart beside the other pieces, each in its part's place on the op's grid.
// deck.table's writer measures the table at the op's type scale and writes it, its body rows stretched to the part's
// height; deck.chart's writer makes the chart. Neither joins the op's group, so each stays a table or a chart the
// other tools edit.
import type { RefusalReason } from "@agentic-office/contracts";
import type { Emu, NewTable, OpId, PartTable } from "@agentic-office/types";
import { MIN_CHART, planAddChart } from "../../chart-add.ts";
import type { Placed } from "../../content-area.ts";
import type { DeckWork } from "../../work.ts";
import { measureTable, writeTable, type Measured, type TableMarks } from "../../table/add.ts";
import { box, type Part } from "./grid.ts";
import { BASE, pt } from "./looks.ts";
import type { PartAt } from "./needs.ts";

/** What a frame needs of its composed op: model.ts's ComposeCtx, which imports this file's types. */
interface ComposeCtx {
  readonly w: DeckWork;
  readonly index: number;
  readonly at: Placed;
}

export interface FrameSized {
  readonly frame: true;
  readonly part: Part;
  readonly x: number;
  readonly w: number;
  readonly natural: number;
  /** The table measured at this scale; null for a chart. */
  readonly table: Measured | null;
  readonly sizePt: number;
}
/** A table or chart part placed: its measure and its box. */
export interface FrameAt {
  readonly sized: FrameSized;
  readonly box: ReturnType<typeof box>;
}

export const isFramePart = (p: Part): boolean => p.table !== null || p.chart !== null;

const fold = (s: string | undefined): string => (s ?? "").trim().toLowerCase();
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

/** The column a header cell's text names, else the row a first cell's text names; or the refusal. */
function marksOf(t: PartTable, k: number, path: string): TableMarks | RefusalReason {
  const badgePt = pt(BASE.badge, Math.min(k, 1.2));
  const none = { column: null, row: null, badge: null, badgePt };
  if (t.emphasis === null) return none;
  const head = t.rows[0] ?? [];
  const column = head.findIndex((h) => fold(h) === fold(t.emphasis ?? ""));
  const row = t.rows.findIndex((r, i) => i > 0 && fold(r[0]) === fold(t.emphasis ?? ""));
  if (column < 0 && row < 0)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `${path}.emphasis`,
          problem: `"${t.emphasis}" is no header cell and no row's first cell`,
          expected: `one of ${head
            .filter((h) => h.trim() !== "")
            .map((h) => `"${h}"`)
            .join(", ")}`,
          didYouMean: null,
        },
      ],
    };
  return column >= 0 ? { ...none, column, badge: t.badge } : { ...none, row, badge: t.badge };
}

const tableOf = (t: PartTable, sizePt: number): NewTable => ({
  rows: t.rows,
  header: true,
  widths: null,
  sizePt,
  alt: null,
});

const placed = (
  c: ComposeCtx,
  b: ReturnType<typeof box>,
  placeholder: Placed["placeholder"] = null,
): Placed => ({
  slide: c.at.slide,
  placeholder,
  ph: placeholder !== null,
  box: b,
  where: placeholder === null ? "in its part" : "in the content placeholder",
  narrowed: false,
});

/** The refusal a table part earns, checked once before any scale is tried: an emphasis naming no cell, a cell's text. */
export function frameProblem(c: ComposeCtx, parts: readonly Part[]): RefusalReason | null {
  for (const [k, p] of parts.entries()) {
    if (p.table === null) continue;
    const marks = marksOf(p.table, 1, `ops[${c.index}].parts[${k}]`);
    if ("code" in marks) return marks;
    const m = measureTable(c.w, placed(c, c.at.box), tableOf(p.table, BASE.text), marks, c.index);
    if ("code" in m) return m;
  }
  return null;
}

/** What a part needs at scale k: its table measured at its width, its text the op's; a chart its least height. */
export function frameNeeds(c: ComposeCtx, at: PartAt, k: number): FrameSized | string {
  const p = at.part;
  // A table reads densely: its text grows with the op's to 18 pt at most.
  const sizePt = pt(BASE.text, Math.min(k, 1.2));
  const base = { frame: true, part: p, x: at.x, w: at.w, sizePt } as const;
  if (p.table === null) return { ...base, natural: MIN_CHART, table: null };
  const marks = marksOf(p.table, k, "");
  if ("code" in marks) return "an emphasis that names no cell";
  const where = box(at.x, c.at.box.y, at.w, c.at.box.h);
  const m = measureTable(c.w, placed(c, where), tableOf(p.table, sizePt), marks, c.index);
  if ("code" in m) return `the table cannot be measured (${m.code})`;
  return { ...base, natural: sum(m.heights), table: m };
}

/** The body rows grown alike so the table fills `h`; the header keeps its height. */
function stretched(heights: readonly Emu[], h: number): Emu[] {
  const extra = h - sum(heights);
  if (extra <= 0 || heights.length < 2) return [...heights];
  const each = Math.floor(extra / (heights.length - 1));
  return heights.map((x, r) => (r === 0 ? x : x + each) as Emu);
}

/** What the table's receipt adds: its emphasised column or row and the badge on it. */
function emphasisSaid(t: PartTable, m: TableMarks): string {
  const which =
    m.column !== null
      ? `column ${m.column + 1} "${t.rows[0]?.[m.column] ?? ""}"`
      : m.row !== null
        ? `row ${m.row + 1} "${t.rows[m.row]?.[0] ?? ""}"`
        : null;
  if (which === null) return "";
  return `, ${which} emphasised${t.badge === null ? "" : ` under "${t.badge}"`}`;
}

/**
 * The op's tables and charts written in their places, after its pieces; the first refusal stops the op. `taken`: the
 * empty placeholder a lone table takes the place of.
 */
export function writeFrames(
  c: ComposeCtx,
  frames: readonly FrameAt[],
  id: OpId,
  taken: Placed["placeholder"],
): RefusalReason | null {
  for (const f of frames) {
    const p = f.sized.part;
    if (p.table !== null && f.sized.table !== null) {
      const marks = marksOf(p.table, f.sized.sizePt / BASE.text, "");
      if ("code" in marks) return marks;
      const heights = stretched(f.sized.table.heights, f.box.h);
      const at = { index: c.index, id, marked: emphasisSaid(p.table, marks) };
      const t = tableOf(p.table, f.sized.sizePt);
      const r = writeTable(c.w, placed(c, f.box, taken), t, f.sized.table, heights, at);
      if (r !== null) return r;
      continue;
    }
    const chart = p.chart;
    const slide = c.w.bound.anchorOf(c.at.slide.slide.key, "slide", []);
    if (chart === null || slide === null) continue;
    const r = planAddChart(
      c.w,
      {
        op: "add_chart",
        kind: chart.chart,
        slide,
        into: null,
        box: f.box,
        title: chart.title ?? null,
        categories: chart.categories,
        series: chart.series,
        alt: chart.alt ?? null,
        numberFormat: chart.numberFormat ?? null,
        ...(chart.stack === undefined ? {} : { stack: chart.stack }),
        ...(chart.seriesPlaces === undefined ? {} : { places: chart.seriesPlaces }),
        ...(chart.axes === undefined ? {} : { axes: chart.axes }),
      },
      c.index,
      id,
    );
    if (r !== null) return r;
  }
  return null;
}
