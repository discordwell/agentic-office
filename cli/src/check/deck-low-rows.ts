// A table whose foot runs past its place, by its rows: a program may store a taller frame round them than they take, as
// LibreOffice does; and a script that adds a row copies the height of the others, which stay as tall as they are stored
// though their words would fit. Smaller words or other columns lift nothing there; lower rows do, or both together: a
// save of ao's lets the rows shrink with their words, another program keeps the height that is stored.
import { listed, type StillFault } from "@agentic-office/service/ao/found";
import type { Slide } from "@agentic-office/deck/found/drawn-slide";

const PAST = /^the table's foot runs ([\d.]+) in past /u;
const EMU = 914_400;
/** Rows that reach under this past the place show in no slide, 0.12 in, as a check counts any overrun. */
const SEEN = 0.12 * EMU;
/** Room in a row that is no rounding: what a dozen rows have of it takes the last one in. */
const FREE = 0.02 * EMU;
/** Inches to the hundredth, `up` to the next one, for what must go at the least. */
const inches = (emu: number, up = false): string => (Math[up ? "ceil" : "floor"](emu / (EMU / 100)) / 100).toFixed(2);
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

/** Rows by their numbers, those one under the other from the first to the last: "rows 1 to 3 and 5". */
function rowsOf(numbers: readonly number[]): string {
  const runs = numbers.filter((n) => !numbers.includes(n - 1)).flatMap((from) => {
    let to = from;
    while (numbers.includes(to + 1)) to++;
    return to > from + 1 ? [`${from} to ${to}`] : [from, to].slice(0, to - from + 1).map(String);
  });
  return `row${numbers.length === 1 ? "" : "s"} ${listed(runs)}`;
}

/** A fix of other widths or smaller words, which take the rows down only where these go down too. */
const withRows = (fix: string): string => (/\btext at |^set its column widths/iu.test(fix) ? fix.replace(/,? to keep it inside/u, ", and its rows no higher than the words then need, to keep it inside") : fix);

/** The fix of such a fault, its own or lower rows; null where the rows themselves stay in their place. */
export function tableFoot(f: StillFault, slide: Slide | null, own: string): string | null {
  const [by, path] = [PAST.exec(f.seen)?.[1], slide?.at.get(f.key.slice(0, f.key.indexOf(">")))];
  const [piece, , extent] = slide?.fit.all.find(([, at]) => at === path) ?? [];
  if (by === undefined || path === undefined || piece?.table == null || extent === undefined || slide === null) return own;
  const fix = withRows(own);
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
  const [which, of] = high.length === rows.length ? ["its rows", "them"] : [rowsOf(high.map((r) => r + 1)), high.length === 1 ? "it" : "them"];
  return `Make ${which} lower, by ${inches(over, true)} in${high.length === 1 ? "" : " together"}: the words leave ${inches(room)} in of ${of} free`;
}
