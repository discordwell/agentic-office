// A table whose foot runs past its place, by its rows: a program may store a taller frame round them than they take, as
// LibreOffice does; and a script that adds a row copies the height of the others, which stay as tall as they are stored
// though their words would fit. Smaller words or other columns lift nothing there; lower rows do.
import type { StillFault } from "../still-faults.ts";
import type { Slide } from "./drawn-slide.ts";

const PAST = /^the table's foot runs ([\d.]+) in past /u;
const EMU = 914_400;
/** Rows that reach under this past the place show in no slide, 0.12 in, as a check counts any overrun. */
const SEEN = 0.12 * EMU;
const inches = (emu: number): string => (Math.floor(emu / (EMU / 100)) / 100).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

/** The fix of such a fault, its own or lower rows; null where the rows themselves stay in their place. */
export function tableFoot(f: StillFault, slide: Slide | null, fix: string): string | null {
  const [by, path] = [PAST.exec(f.seen)?.[1], slide?.at.get(f.key.slice(0, f.key.indexOf(">")))];
  const [piece, , extent] = slide?.fit.all.find(([, at]) => at === path) ?? [];
  if (by === undefined || path === undefined || piece?.table == null || extent === undefined || slide === null) return fix;
  const { rows } = piece.table;
  const cells = slide.fit.fit.bodies.filter((b) => b.cell !== undefined && b.path.join() === path.join());
  // A cell over several rows says nothing of one of them, and words that were not laid out nothing at all.
  if (rows.some((row) => row.cells.some((c) => c.rowSpan > 1)) || cells.some((b) => b.layout.status === "not_computed")) return fix;
  const needs = rows.map((_, r) => Math.max(0, ...cells.filter((b) => b.cell?.[0] === r).map((b) => b.layout.needs)));
  const [tall, words] = [sum(rows.map((row, r) => Math.max(row.h, needs[r] ?? 0))), sum(needs)];
  const room = extent.box.h - Number(by) * EMU;
  if (tall - room < SEEN) return null;
  return words > room ? fix : `Make its rows lower, ${inches(room)} in together and not ${inches(tall)} in: its words need ${inches(words)} in`;
}
