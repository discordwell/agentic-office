// A table whose foot runs past its place, by its rows: a program may store a taller frame round them than they take, as
// LibreOffice does; and a script that adds a row copies the height of the others, which stay as tall as they are stored
// though their words would fit. Smaller words or other columns lift nothing there; lower rows do.
import type { StillFault } from "../still-faults.ts";
import { listed } from "./book-places.ts";
import type { Slide } from "./drawn-slide.ts";

const PAST = /^the table's foot runs ([\d.]+) in past /u;
const EMU = 914_400;
/** Rows that reach under this past the place show in no slide, 0.12 in, as a check counts any overrun. */
const SEEN = 0.12 * EMU;
/** Room in a row that a script can take off it and a reader sees. */
const FREE = 0.05 * EMU;
/** Inches to the hundredth, `up` to the next one, for what must go at the least. */
const inches = (emu: number, up = false): string => (Math[up ? "ceil" : "floor"](emu / (EMU / 100)) / 100).toFixed(2);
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
  const free = rows.map((row, r) => Math.max(0, row.h - (needs[r] ?? 0)));
  const over = sum(rows.map((row, r) => Math.max(row.h, needs[r] ?? 0))) - (extent.box.h - Number(by) * EMU);
  if (over < SEEN) return null;
  const high = free.flatMap((room, r) => (room >= FREE ? [r] : []));
  const room = sum(high.map((r) => free[r] ?? 0));
  if (room < over) return fix;
  const [which, of] = high.length === rows.length ? ["its rows", "them"] : [`row${high.length === 1 ? "" : "s"} ${listed(high.map((r) => String(r + 1)))}`, high.length === 1 ? "it" : "them"];
  return `Make ${which} lower, by ${inches(over, true)} in${high.length === 1 ? "" : " together"}: the words leave ${inches(room)} in of ${of} free`;
}
