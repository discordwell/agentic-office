// Text drawn over another piece, as a slide's file shows it: the engine's ⚑ between two pieces, the folder's words over
// what the layout or master draws (over.ts) and under a piece in front of them (under.ts), each with the move or size
// that clears it. Words just above a drawing's ink are the same fault as words over it, keyed by the drawing alone.
// Two pieces on one another may show it on each of them, and in several of these ways: that is one fault.

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
/** A fault a slide file shows: the piece it is on, a key that stays while the fault does, and its line. */
export interface Overlap {
  readonly piece: string;
  readonly key: string;
  readonly text: string;
  readonly line: number;
  /** How far the two reach into one another, in inches, by which the fault is worse or not, where its text's move is longer. */
  readonly reach?: number | null;
}

const PIECE = /^ *(\{([a-z0-9]+)\} .*?) · x ([\d.-]+) y ([\d.-]+) w ([\d.-]+) h ([\d.-]+)/u;
/** Words over a drawing, or within PowerPoint's margin above its ink (over.ts), or under a piece in front (under.ts). */
const OVER = /^words (?:over |under |\d+\.\d\d in above )/u;
/** One fault, whatever its distance and the stretch of ink it names: the drawing and its frame. */
const overKey = (fact: string): string =>
  fact.replace(/^words \d+\.\d\d in above /u, "words over ").split(/ \(|, /u)[0] ?? fact;

const IN_FRONT =
  /^ *⚑ (in front of .*\{([a-z0-9]+)\}, overlapping it by ([\d.]+) × ([\d.]+) in(?:, covering its text)?)(?:, ([\d.]+) in inside its (top|bottom|left|right) edge)?(.*)$/u;

/** The move a fault's words name to clear it, in inches; null when they name none. */
export const reachOf = (text: string): number | null => {
  const m = /\b(?:up|down|left|right) (\d+\.\d\d) in (?:clears it|sets it whole on )/u.exec(text);
  return m === null ? null : Number(m[1]);
};

/**
 * Each fault by its key, with its size: a key's largest, since the stretches a key gathers (words over one drawing,
 * or over several the line names alike) are one fault, cleared by the move that clears them all.
 */
export function largestByKey(
  faults: readonly { readonly key: string; readonly size: number | null }[],
): Map<string, number | null> {
  const out = new Map<string, number | null>();
  for (const { key, size } of faults) {
    const was = out.get(key) ?? null;
    out.set(key, was === null || size === null ? (size ?? was) : Math.max(was, size));
  }
  return out;
}

/**
 * How far a piece goes each way along one axis to clear another, `over` the length the two share there: that length,
 * from the side it comes in by, but where one holds the other end to end it has the rest of the way to go too. Words
 * past a box reach further than the box tells, so a way by the boxes that is less than the length shared is not used.
 */
function waysOut(front: readonly [number, number], other: readonly [number, number], over: number): [number, number] {
  const [back, on] = [front[0] + front[1] - other[0], other[0] + other[1] - front[0]];
  const holds = (a: readonly [number, number], b: readonly [number, number]): boolean => a[0] <= b[0] + 0.01 && a[0] + a[1] >= b[0] + b[1] - 0.01;
  if ((holds(front, other) || holds(other, front) || over >= front[1] - 0.01) && Math.min(back, on) >= over - 0.01) return [back, on];
  return front[0] + front[1] / 2 < other[0] + other[1] / 2 ? [over, Infinity] : [Infinity, over];
}

/** A piece as its slide's file shows it: its box, its name, the place of its line, and whether its foot has a ⚑ with its own way to clear it. */
interface Placed {
  readonly anchor: string;
  readonly box: Box;
  readonly name: string;
  readonly at: number;
  readonly tooTall: boolean;
}

/** The pieces that stand where their layout has them on every slide, which no other piece's overlap moves. */
const LAID: ReadonlySet<string> = new Set(["title", "subtitle", "date", "footer", "slide number"]);

interface Move {
  readonly side: "up" | "down" | "left" | "right";
  readonly by: number;
}
const said = ({ side, by }: Move): string => `${side} ${by.toFixed(2)} in`;

/** Two places of hundredths of an inch that differ by less are one. */
const ROUNDED = 0.015;

/** The move that sets a piece whole on a panel it runs past on one side, as a step past its lane's end; null where no such move does. */
function ontoPanel(front: Box, panel: Box): Move | null {
  const past = (at: number, long: number, from: number, whole: number): number => {
    if (long > whole) return Infinity;
    const by = at < from ? from - at : Math.min(0, from + whole - at - long);
    return Math.abs(by) < ROUNDED ? 0 : by;
  };
  const [x, y] = [past(front.x, front.w, panel.x, panel.w), past(front.y, front.h, panel.y, panel.h)];
  if ((x === 0) === (y === 0)) return null;
  return y === 0 ? { side: x < 0 ? "left" : "right", by: Math.abs(x) } : { side: y < 0 ? "up" : "down", by: Math.abs(y) };
}

/** How far two pieces overlap, in inches, and the front one's way to clear the other where the slide's file names it. */
interface Shared {
  readonly w: number;
  readonly h: number;
  readonly way: Move | null;
}

/** The way a front piece goes across an edge of the one behind it, and the way that one goes instead. */
const ACROSS = { top: "up", bottom: "down", left: "left", right: "right" } as const;
const BACK = { up: "down", down: "up", left: "right", right: "left" } as const;

/** What clears an overlap of two pieces: the front one's least move, or the other's where that is laid. */
function clears(front: Placed | undefined, other: Placed | undefined, isPanel: (p: Placed) => boolean, shared: Shared): string {
  if (front === undefined || other === undefined) return "";
  const [a, b] = [LAID.has(front.name), LAID.has(other.name)];
  const tall = a && other.tooTall ? other : b && front.tooTall ? front : null;
  if (tall !== null) return `; the ⚑ on {${tall.anchor}}'s foot says what clears it`;
  if (a && b) return "";
  if (a) return `; moving {${other.anchor}} ${said(moveOf(other.box, front.box, shared, shared.way === null ? null : { ...shared.way, side: BACK[shared.way.side] }))} clears it`;
  const [off, onto] = [moveOf(front.box, other.box, shared, shared.way), isPanel(other) ? ontoPanel(front.box, other.box) : null];
  return onto !== null && onto.by < off.by ? `; moving it ${said(onto)} sets it whole on {${other.anchor}}` : `; moving it ${said(off)} clears it`;
}

/**
 * The least move of a piece that clears an overlap, by the boxes; `way`, where the slide's file names one, unless the
 * boxes go as far that way: it counts the words of a tall box, and the rows a table has under its frame.
 */
function moveOf(front: Box, other: Box, { w, h }: Shared, way: Move | null): Move {
  const [up, down] = waysOut([front.y, front.h], [other.y, other.h], h);
  const [left, right] = waysOut([front.x, front.w], [other.x, other.w], w);
  const ways: readonly Move[] = [{ side: "up", by: up }, { side: "down", by: down }, { side: "left", by: left }, { side: "right", by: right }];
  const least = ways.reduce((best, x) => (x.by < best.by - 0.001 ? x : best));
  return way === null || (least.side === way.side && least.by >= way.by) ? least : way;
}

/** Whether the piece whose line is at `i` holds no words: a panel, or a picture with its alt text. */
function isBare(lines: readonly string[], i: number): boolean {
  const own = lines[i] ?? "";
  const depth = (l: string): number => l.length - l.trimStart().length;
  const end = lines.findIndex((l, k) => k > i && depth(l) <= depth(own));
  const under = lines.slice(i + 1, end < 0 ? undefined : end);
  return !/: |:$/u.test(own) && under.every((l) => /^ *(?:⚑|alt(?: title)?:)/u.test(l));
}

/** Each overlap a slide file shows, by the piece it is on. */
export function overlapsIn(text: string): Overlap[] {
  const placed = new Map<string, Placed>();
  const lines = text.split("\n");
  let last = "";
  for (const [at, l] of lines.entries()) {
    const m = PIECE.exec(l);
    if (m !== null) {
      const [, head = "", anchor = "", x, y, w, h] = m;
      const name = head.replace(/^\{[a-z0-9]+\} /u, "").split(" · ")[0] ?? "";
      placed.set(anchor, { anchor, name, box: { x: Number(x), y: Number(y), w: Number(w), h: Number(h) }, at, tooTall: false });
      last = anchor;
    } else if (/^ *⚑ the table's foot runs /u.test(l)) {
      const own = placed.get(last);
      if (own !== undefined) placed.set(last, { ...own, tooTall: true });
    }
  }
  const isPanel = (p: Placed): boolean => /rectangle$/u.test(p.name) && isBare(lines, p.at);
  const out: Overlap[] = [];
  let piece: { readonly head: string; readonly anchor: string; readonly at: number } | null = null;
  for (const [i, l] of lines.entries()) {
    const m = PIECE.exec(l);
    if (m !== null) {
      piece = { head: m[1] ?? "", anchor: m[2] ?? "", at: i };
      // A piece's own words follow its facts after ": ", which no fact holds.
      const facts = l.split(": ")[0]?.split(" · ") ?? [];
      for (const f of facts.filter((x) => OVER.test(x)))
        out.push({ piece: piece.head, key: `${piece.anchor}>${overKey(f)}`, text: f, line: i + 1 });
      continue;
    }
    const f = IN_FRONT.exec(l);
    if (f === null || piece === null) continue;
    const [, said = "", other = "", w = "", h = "", by, edge, more = ""] = f;
    const way = by === undefined ? null : { side: ACROSS[edge as keyof typeof ACROSS], by: Number(by) };
    const [a, b, shared] = [placed.get(piece.anchor), placed.get(other), { w: Number(w), h: Number(h), way: null }];
    const move = clears(a, b, isPanel, { ...shared, way });
    const hides = said.includes("covering its text") && isBare(lines, piece.at);
    const behind = hides ? `${move === "" ? ";" : ", or"} its line moved above {${other}}'s draws it behind` : "";
    out.push({
      piece: piece.head,
      key: `${piece.anchor}>${other}`,
      text: `${said}${more}${move}${behind}`,
      line: i + 1,
      ...(way === null ? {} : { reach: reachOf(clears(a, b, isPanel, shared)) }),
    });
  }
  return out;
}


/** The start of a fact that counts a line more than the folder does, where a face's own widths are not here (unsure.ts). */
export const LINE_MORE = "with a line more, ";
/** Whether a fault is sure: none that hangs on the widths of a face that is not here. */
export const isSure = (text: string): boolean => !/^(?:⚑ may overflow|with a line more, )/u.test(text);

export interface Pair {
  /** The two pieces, the same whichever of them the fault is on. */
  readonly of: string;
  /** The one in front, where the fault says; null where their words alone meet. */
  readonly front: string | null;
  readonly sure: boolean;
}
/** The two pieces a fault is between, from its key; null for one of a piece alone. */
export function pairOf(key: string): Pair | null {
  const [own = "", at = ""] = key.split(">");
  const over = /^([a-z0-9]{6})$/u.exec(at)?.[1];
  const other = over ?? /\{([a-z0-9]{6})\}/u.exec(at)?.[1];
  if (other === undefined) return null;
  const front = over !== undefined ? own : at.startsWith("words under ") ? other : null;
  return { of: [own, other].sort().join(" "), front, sure: isSure(at) };
}

/** Whether two pieces a fault is between stood so on one another in the faults of `keys`: the same in front, as sure. */
export function pairsIn(keys: Iterable<string>): (key: string) => boolean {
  const had = [...keys].flatMap((k) => pairOf(k) ?? []);
  return (key) => {
    const now = pairOf(key);
    const same = (x: Pair): boolean => x.of === now?.of && (x.front === now.front || x.front === null || now.front === null);
    return had.some((x) => same(x) && (x.sure || now?.sure === false));
  };
}

/** Words a piece hides say most of two pieces on one another, then words over the other, then how far they overlap. */
const SAYS = ["words under ", "words ", "in front of "];
const says = (text: string): number => {
  const at = SAYS.findIndex((x) => text.startsWith(x));
  return at < 0 ? SAYS.length : at;
};

/** The faults of one slide, those between the same two pieces once: the one that says most of what a viewer sees. */
export function onePerPair<T extends Overlap>(faults: readonly T[]): T[] {
  const best = new Map<string, T>();
  for (const f of faults) {
    const pair = pairOf(f.key)?.of ?? null;
    const had = pair === null ? undefined : best.get(pair);
    if (pair !== null && (had === undefined || says(f.text) < says(had.text))) best.set(pair, f);
  }
  return faults.filter((f) => {
    const pair = pairOf(f.key)?.of ?? null;
    return pair === null || best.get(pair) === f;
  });
}
