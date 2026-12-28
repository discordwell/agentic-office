// What a page shows after a change of its words: each letter PDFium reads on it where it was planned and no other, and
// a drawing of it the same as before everywhere but where the words changed.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { decodePng, type Pixels } from "../projection/png.ts";
import { displaySize, isGenerated, type EngineChar, type PageModel } from "../read/index.ts";
import type { Move } from "./page.ts";
import type { PlannedLetter } from "./planned.ts";

/** Pixels a point is drawn as: enough that a full stop is some of them. */
const SCALE = 2;
/** Points round a box a letter's ink may reach past it. */
const PAD = 2;
/** The least a colour differs by that a reader's eye could tell. */
const DIFFERS = 24;

const drawn = async (engine: EngineDoc, page: number, longSidePx: number): Promise<Pixels> =>
  decodePng(await engine.render(page, { longSidePx, clip: null, withForms: true, loose: true }));

/** For each row of pixels of a page with parts moved down, the row it was in; -1 for one that shows new paper. */
function rowsBefore(height: number, perPoint: number, moves: readonly Move[]): Int32Array {
  const rows = Int32Array.from({ length: height }, (_, y) => y);
  for (const m of moves) {
    const [from, to, by] = [Math.ceil(m.level * perPoint), Math.floor(m.end * perPoint), Math.round(m.by * perPoint)];
    const was = rows.slice();
    for (let y = from; y <= Math.min(height - 1, to + by); y++) rows[y] = y < from + by ? -1 : (was[y - by] ?? -1);
  }
  return rows;
}

/**
 * Whether page `index` of `after` is drawn as `before` draws it outside `boxes`, its parts moved down as `moves` has it.
 * `aside`: a letter's edge may stand a pixel aside, half a point, as where widths that a viewer rounds add up otherwise.
 */
export async function sameOutside(
  before: EngineDoc,
  after: EngineDoc,
  page: PageModel,
  index: number,
  boxes: readonly Rect[],
  moves: readonly Move[],
  aside = false,
): Promise<boolean> {
  const { w, h } = displaySize(page);
  const long = Math.min(4000, Math.round(Math.max(w, h) * SCALE));
  const [a, b] = [await drawn(before, index, long), await drawn(after, index, long)];
  if (a.width !== b.width || a.height !== b.height) return false;
  const [sx, sy] = [a.width / w, a.height / h];
  const inside = new Uint8Array(a.width * a.height);
  for (const r of boxes) {
    const [x0, x1] = [Math.floor((r.x0 - PAD) * sx), Math.ceil((r.x1 + PAD) * sx)];
    for (let y = Math.max(0, Math.floor((r.top - PAD) * sy)); y < Math.min(a.height, Math.ceil((r.bottom + PAD) * sy)); y++)
      inside.fill(1, y * a.width + Math.max(0, x0), y * a.width + Math.min(a.width, Math.max(0, x1)));
  }
  /** How light a drawing is round a pixel, with those beside it. */
  const round = (p: Pixels, k: number, c: number): number => {
    const [x, y] = [k % a.width, Math.floor(k / a.width)];
    let [sum, n] = [0, 0];
    for (let v = Math.max(0, y - 1); v <= Math.min(a.height - 1, y + 1); v++)
      for (let u = Math.max(0, x - 1); u <= Math.min(a.width - 1, x + 1); u++) [sum, n] = [sum + (p.rgb[3 * (v * a.width + u) + c] ?? 0), n + 1];
    return sum / n;
  };
  const rows = rowsBefore(a.height, sy, moves);
  for (let k = 0; k < inside.length; k++) {
    const y = Math.floor(k / a.width);
    const was = rows[y] ?? -1;
    if (inside[k] === 1 || was < 0) continue;
    const off = 3 * (y - was) * a.width;
    for (let c = 3 * k; c < 3 * k + 3; c++)
      if (Math.abs((a.rgb[c - off] ?? 0) - (b.rgb[c] ?? 0)) > DIFFERS && !(aside && Math.abs(round(a, k, c - 3 * k) - round(b, k, c - 3 * k)) <= 2 * DIFFERS)) return false;
  }
  return true;
}

/** How far off its place PDFium may read a letter, along its line and across it, in ems: it rounds widths. */
const ALONG = 0.3;
const ACROSS = 0.15;

const said = (ch: string): string => (ch === "\u0002" ? "-" : ch.normalize("NFKC"));

/** Whether the characters read on a page are the letters planned, each in its place, and no others. */
export function asPlanned(letters: readonly PlannedLetter[], chars: readonly EngineChar[]): boolean {
  const rows = new Map<number, EngineChar[]>();
  const read = chars.filter((c) => !isGenerated(c) && c.ch.trim() !== "");
  for (const c of read) {
    const row = Math.round(c.origin.y);
    rows.set(row, [...(rows.get(row) ?? []), c]);
  }
  const used = new Set<EngineChar>();
  const found = (l: PlannedLetter): boolean => {
    const em = Math.max(l.size, 1);
    const reach = Math.ceil(ALONG * em);
    let best: EngineChar | null = null;
    let off = Number.POSITIVE_INFINITY;
    for (let y = Math.round(l.y) - reach; y <= Math.round(l.y) + reach; y++)
      for (const c of rows.get(y) ?? []) {
        const [dx, dy] = [Math.abs(c.origin.x - l.x) / em, Math.abs(c.origin.y - l.y) / em];
        const near = Math.max(dx, dy) <= ALONG && Math.min(dx, dy) <= ACROSS;
        if (used.has(c) || said(c.ch) !== said(l.ch) || !near || dx + dy >= off) continue;
        [best, off] = [c, dx + dy];
      }
    if (best !== null) used.add(best);
    return best !== null;
  };
  return letters.length === read.length && letters.every(found);
}
