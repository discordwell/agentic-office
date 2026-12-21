// A table's rows after a deck.table op: even where their text allows. Every row is as tall as the table's shortest row
// of text was before the op, the height the deck gave its rows, or taller where its text needs more; a row given more
// than its text needs, or left tall by text it no longer holds, comes back to that height. When the rows at that
// height would run past the table's room, the height shrinks until the table fits, down to each row's text. The room
// ends at the content area's foot and above the footer zone, or at the table's old foot. A height asked for the table
// itself, a new one's box or an op's, is shared among its rows (sharedRows).
import type { Box, Emu } from "@agentic-office/types";
import type { DeckModel, SlideModel } from "../../pml/index.ts";
import { layoutOf, masterOf } from "../../pml/index.ts";
import type { GridRow } from "./grid.ts";

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);
const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);
/** A slide with no date, footer or slide number keeps this much of its foot clear. */
const FOOT_MARGIN = IN / 2;

/**
 * The top of the footer zone: the highest date, footer or slide number in the slide's lower half, else in its
 * layout's, else a margin from the slide's foot.
 */
export function footerTop(deck: DeckModel, slide: SlideModel): Emu {
  const low = (y: number): boolean => y > deck.size.cy / 2;
  const own = slide.pieces.flatMap((p) =>
    FOOTERS.has(p.placeholder?.type ?? "") && p.boxFrom !== "none" && low(p.box.y) ? [p.box.y] : [],
  );
  const master = masterOf(deck, slide);
  const layout = (layoutOf(deck, slide)?.placeholders ?? []).flatMap((p) => {
    if (!FOOTERS.has(p.type)) return [];
    const box = p.box ?? master?.placeholders.find((m) => m.type === p.type)?.box ?? null;
    return box === null || !low(box.y) ? [] : [box.y];
  });
  const tops = own.length > 0 ? own : layout;
  return (tops.length > 0 ? Math.min(...tops) : deck.size.cy - FOOT_MARGIN) as Emu;
}

/** The flag for a table whose foot runs into the footer zone, with what would keep it clear; "" when it is clear. */
export function footerFlag(bottom: number, footer: number): string {
  if (bottom <= footer) return "";
  return `; ⚑ its foot, y ${inches(bottom)}, runs ${inches(bottom - footer)} in into the footer zone, which starts at y ${inches(footer)}: fewer rows, shorter text or a wider table keeps it clear`;
}

/** How tall the table may grow from its top: to the content area's foot, never into the footer zone. */
export function roomOf(top: number, was: number, area: Box | null, footer: number): number {
  const foot = area === null ? footer : Math.min(area.y + area.h, footer);
  return Math.max(was, foot - top);
}

export interface Rows {
  readonly heights: Emu[];
  /** What the receipt says of the rows. */
  readonly said: string;
}

/**
 * The rows' heights that add up to `total`, in the proportions of `was`, each at least its text's `need`; `need` where
 * that is more than `total` in all.
 */
export function sharedRows(was: readonly number[], need: readonly number[], total: number): Emu[] {
  const at = need.map((n) => Math.ceil(n));
  // A row whose share is less than its text keeps its text's height, and the others share what is left.
  let free = at.map((_, r) => r);
  for (;;) {
    const left = total - sum(at.filter((_, r) => !free.includes(r)));
    const parts = sum(free.map((r) => was[r] ?? 0));
    const share = (r: number): number => ((was[r] ?? 0) * left) / parts;
    const short = free.filter((r) => share(r) < (at[r] ?? 0));
    if (free.length === 0 || short.length === free.length) return at.map((h) => h as Emu);
    if (short.length === 0) {
      for (const r of free) at[r] = Math.floor(share(r));
      const last = free.at(-1) ?? 0;
      at[last] = (at[last] ?? 0) + Math.round(total) - sum(at);
      return at.map((h) => h as Emu);
    }
    free = free.filter((r) => !short.includes(r));
  }
}

const hasText = (row: GridRow): boolean => row.cells.some((c) => c.text.trim() !== "");

/**
 * The rows' heights and the receipt's words for them: `need` is each row's text at the new widths, `header` whether
 * the first row is the table's header, which keeps its own height up to the others'. Rows the op made, rows with no
 * text and the header do not set the height.
 */
export function evenRows(
  rows: readonly GridRow[],
  need: readonly number[],
  header: boolean,
  room: number,
): Rows {
  const given = rows.flatMap((row, r) =>
    (header && r === 0) || row.origin === null || !hasText(row) ? [] : [row.h],
  );
  const was = given.length === 0 ? 0 : Math.min(...given);
  const at = (p: number): Emu[] =>
    rows.map((row, r) => {
      const floor = header && r === 0 ? Math.min(row.h, p) : p;
      return Math.ceil(Math.max(need[r] ?? 0, floor)) as Emu;
    });
  let p = was;
  if (sum(at(p)) > room) {
    let lo = 0;
    let hi = was;
    for (let k = 0; k < 32 && hi - lo > 1; k++) {
      const mid = (lo + hi) / 2;
      if (sum(at(mid)) <= room) lo = mid;
      else hi = mid;
    }
    p = Math.floor(lo);
  }
  const heights = at(p);
  if (p < 1) return { heights, said: "rows as tall as their text" };
  const taller = heights.filter((h, r) => !(header && r === 0) && h > Math.ceil(p)).length;
  const more = taller === 0 ? "" : `, ${taller} taller for ${taller === 1 ? "its" : "their"} text`;
  const shrunk =
    inches(p) === inches(was) ? "" : ` (were ${inches(was)} in, to keep the table in its room)`;
  return { heights, said: `rows even at ${inches(p)} in${shrunk}${more}` };
}
