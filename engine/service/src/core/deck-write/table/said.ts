// What a table op tells the receipt: the table after the change, as a read prints it, with its size, style, column
// widths, the columns of figures set right, and whether it fits the box it was given or by how much it does not; then
// each row with its cells' anchors. A new table and its cells are made and declared; an edited table is declared at
// its new box, and its new cells are made.
import type { AnchorId, Box, Emu, OpId } from "@agentic-office/types";
import type { DeckWork } from "../work.ts";
import { footerFlag } from "./rows.ts";
import { THEME_STYLE_ID } from "../../pieces/own-tables.ts";

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);
/** The words of a new table's line that say why its text is smaller than its deck's, which a save's receipt repeats. */
export const WHOLE_WORDS = "as a larger size breaks a word inside its column";
const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

export interface TableTold {
  readonly op: OpId;
  readonly slide: number;
  readonly anchor: AnchorId;
  /** "in the content placeholder", "row 5 deleted (\"Larkspur portal\")". */
  readonly what: string;
  readonly styleId: string;
  readonly widths: readonly Emu[];
  readonly heights: readonly Emu[];
  /** Its frame's size, where that is not its columns' and rows'. */
  readonly extent?: { readonly cx: Emu; readonly cy: Emu };
  /** The box the table was given; null for a table edited where it stands. */
  readonly box: Box | null;
  /** The top of the slide's footer zone (rows.ts). */
  readonly footer: Emu;
  readonly x: Emu;
  readonly y: Emu;
  readonly approximate: boolean;
  /** The columns too narrow for their longest word, which breaks. */
  readonly narrow: boolean;
  /** The size ao set a new table's text at for its longest words to fit their columns, where its line named none. */
  readonly smaller?: number | null;
  readonly right: readonly boolean[];
  readonly header: boolean;
  readonly cells: readonly (readonly { readonly text: string; readonly anchor: AnchorId }[])[];
}

function styleName(w: DeckWork, id: string): string {
  const s = w.state.deck.tableStyles.styles.get(id.toUpperCase());
  return s?.name ?? (id === THEME_STYLE_ID ? "Theme Table - Accent 1" : id);
}

function fitLine(t: TableTold): string {
  const needs = sum(t.heights);
  const approx = t.approximate ? ", approximate (a face is drawn here with a substitute)" : "";
  const narrow = `${
    t.narrow ? "; ⚑ some columns are narrower than their longest word, which breaks" : ""
  }${footerFlag(t.y + needs, t.footer)}`;
  if (t.box === null) return `${inches(needs)} in tall${approx}${narrow}`;
  return needs <= t.box.h
    ? `fits its box: needs ${inches(needs)} of ${inches(t.box.h)} in${approx}${narrow}`
    : `⚑ ${inches(needs - t.box.h)} in taller than its box (needs ${inches(needs)} in, has ${inches(t.box.h)} in)${approx}${narrow}`;
}

/** The receipt's lines of a table: its own, then a line per row. */
export function tableLines(w: DeckWork, t: TableTold): string[] {
  const rows = t.cells.length;
  const cols = t.widths.length;
  const right = t.right.flatMap((r, c) => (r ? [String(c + 1)] : []));
  const head = [
    `table {${t.anchor}} on slide ${t.slide} ${t.what}: ${plural(rows, "row")} × ${plural(cols, "column")}${t.header ? " with a header row" : ""}, ${t.styleId === "" ? "no table style" : `table style "${styleName(w, t.styleId)}"`}`,
    `x ${inches(t.x)} y ${inches(t.y)} w ${inches(sum(t.widths))} h ${inches(sum(t.heights))}`,
    `columns ${t.widths.map(inches).join(", ")} in`,
    ...(t.smaller == null ? [] : [`text ${t.smaller} pt, ${WHOLE_WORDS}`]),
    ...(right.length === 0
      ? []
      : [
          `figures aligned right in ${right.length === 1 ? "column" : "columns"} ${right.join(", ")}`,
        ]),
    fitLine(t),
  ].join(" · ");
  const lines = t.cells.map(
    (row, r) => `  row ${r + 1} | ${row.map((c) => `{${c.anchor}} ${c.text}`).join(" | ")}`,
  );
  return [head, ...lines];
}

/** The table piece declared at its box, made when it is new; its said lines kept. */
export function tableTold(w: DeckWork, t: TableTold, made: boolean): void {
  const box = { x: t.x, y: t.y, w: t.extent?.cx ?? (sum(t.widths) as Emu), h: t.extent?.cy ?? (sum(t.heights) as Emu) };
  const label = `table ${t.cells.length} × ${t.widths.length}`;
  if (made)
    w.facts.made.push({
      op: t.op,
      anchor: t.anchor,
      kind: "piece",
      slide: t.slide,
      label,
      from: null,
    });
  w.declare({ op: t.op, anchor: t.anchor, kind: "piece", text: null, box });
  w.facts.said.push(...tableLines(w, t));
}

/** New cells made and declared with their text; a cell with a badge above its text is declared without it. */
export function cellsMade(
  w: DeckWork,
  op: OpId,
  slide: number,
  cells: readonly { readonly text: string; readonly anchor: AnchorId; readonly badge?: boolean }[],
): void {
  for (const c of cells) {
    w.facts.made.push({ op, anchor: c.anchor, kind: "cell", slide, label: c.text, from: null });
    const text = c.badge === true ? null : c.text;
    w.declare({ op, anchor: c.anchor, kind: "cell", text, box: null });
  }
}
