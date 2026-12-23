// The way out of an overflow that keeps the words and their size: a box, or the row of boxes it is one of, made as tall
// as its words need, with what stands under it moved down, where the slide has that room. A receipt that says fewer
// words alone leaves words a person gave to the letter on top of what is under them.

/** A piece on a line of its own, no group's member, with its box in inches: "{a} rectangle · x 0.50 y 2.05 w 2.90 h 1.65". */
const PIECE = /^\{[a-z0-9]+\} (.+?) · x (-?[\d.]+) y (-?[\d.]+) w ([\d.]+) h ([\d.]+)/u;
/** Shapes a slide's own hand placed; a placeholder stands where its layout puts it. */
const BOXES = /^(?:text box|(?:rounded )?rectangle)\b/u;
/** What a layout keeps at a slide's foot. */
const FOOT = /^(?:slide number|footer|date)\b/u;
/** The least left clear under what moves down, and between a taller box and what stands under it. */
const CLEAR = 0.3;
const GAP = 0.2;
/** Two boxes this near in place and height are of one row. */
const SAME = 0.03;

interface Piece {
  readonly line: number;
  readonly name: string;
  readonly y: string;
  readonly h: string;
  readonly top: number;
  readonly foot: number;
}

const piecesIn = (lines: readonly string[]): Piece[] =>
  lines.flatMap((l, i) => {
    const [, name = "", , y = "", , h = ""] = PIECE.exec(l) ?? [];
    return name === "" ? [] : [{ line: i + 1, name, y, h, top: Number(y), foot: Number(y) + Number(h) }];
  });

const listed = (ns: readonly number[]): string =>
  ns.length === 1
    ? `line ${ns[0] ?? ""}`
    : `lines ${ns.slice(0, -1).join(", ")} and ${ns.at(-1) ?? ""}`;

/**
 * What to write on a slide's `lines` so that the piece on line `at`, whose words need `needs` inches, holds them at
 * their size; null where the slide has no room for it. `height`: the slide's, in inches.
 */
function tallerRow(lines: readonly string[], at: number, needs: number, height: number): string | null {
  const all = piecesIn(lines);
  const own = all.find((p) => p.line === at);
  if (own === undefined || !BOXES.test(own.name)) return null;
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= SAME;
  const kind = own.name.split(" ")[0] ?? "";
  const row = all.filter((p) => p.name.startsWith(kind) && near(p.top, own.top) && near(p.foot, own.foot));
  const h = Math.ceil(needs * 20) / 20;
  const more = own.top + h - own.foot;
  const below = all.filter((p) => !FOOT.test(p.name) && p.top >= own.foot - SAME);
  const gap = Math.min(...below.map((p) => p.top)) - own.foot;
  const shift = below.length === 0 ? 0 : Math.max(0, more - Math.max(0, gap - GAP));
  // A piece beside the row that reaches further down, as a lane of a chart or an arrow, would stay while what stands on it moves.
  if (shift > 0 && all.some((p) => !row.includes(p) && p.top < own.foot - SAME && p.foot > own.foot + SAME)) return null;
  const foots = all.filter((p) => FOOT.test(p.name)).map((p) => p.top);
  const last = Math.max(own.top + h, ...below.map((p) => p.foot + shift));
  if (last > Math.min(height - CLEAR, ...foots)) return null;
  const heights = `write \`h ${h.toFixed(2)}\` for \`h ${own.h}\` on ${listed(row.map((p) => p.line))}`;
  const moved = [...Map.groupBy(shift < 0.01 ? [] : below, (p) => p.y)].map(
    ([y, ps]) => `\`y ${(Number(y) + shift).toFixed(2)}\` for \`y ${y}\` on ${listed(ps.map((p) => p.line))}`,
  );
  return `${heights}${moved.length === 0 ? "" : `, and ${moved.join(", ")}`}, which keeps its words and their size`;
}

/** An overflow's words with the height its words need, and what else its line says to do. */
const NEEDS = /^(⚑ overflows by [\d.]+ in \(needs ([\d.]+) in\)): (.+)$/u;
/** Under this many points a smaller text is no better than a taller box. */
const SMALL = 14;

/**
 * An overflow's ⚑, `fault`, with the taller box or row first where no text size mends it, or a small one alone, and the
 * slide has the room; any other fault as it is. `slide`: the slide's file; `height`: the slide's, null where not known.
 */
export function withTaller(fault: string, anchor: string, slide: string, height: number | null): string {
  const [, start = "", needs = "", ways = ""] = NEEDS.exec(fault) ?? [];
  const size = /`· text ([\d.]+) pt`/u.exec(ways)?.[1];
  if (start === "" || height === null || (size !== undefined && Number(size) >= SMALL)) return fault;
  const lines = slide.split("\n");
  const at = lines.findIndex((l) => l.startsWith(`{${anchor}} `)) + 1;
  const taller = tallerRow(lines, at, Number(needs), height);
  const none = /^(no text size down to \d+ pt fits); /u.exec(ways);
  const other = none === null ? `or ${ways}` : `else, as ${none[1] ?? ""}, ${ways.slice(none[0].length)}`;
  return taller === null ? fault : `${start}: ${taller}; ${other}`;
}
