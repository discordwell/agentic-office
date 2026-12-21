// The facts a piece's fit turns on, read off a slide file's piece lines: its box's size, its text's size, insets and
// autofit, and its words. A save that leaves these as they were leaves its fit as it was.
/** A piece's line: its head (anchor and label) and its anchor. */
export const PIECE: RegExp = /^ *(\{([a-z0-9]+)\} .*?) · x [\d.-]+ y /u;

/** A box's size, its text's size, insets and autofit: with its words, what decides whether they fit it. */
const FIT_FACT = /^(?:text \d|inset |autofit )/u;
const BOX = /^x [\d.-]+ y [\d.-]+ (w [\d.]+ h [\d.]+)$/u;

/**
 * Each piece's words and the facts their fit turns on, by its anchor: an overflow of a piece whose these are as they
 * were at open was the deck's own then, though ao open measured none.
 */
export function fitsOf(text: string): Map<string, string> {
  const out = new Map<string, string>();
  let at: { readonly anchor: string; readonly depth: number; readonly parts: string[] } | null = null;
  for (const l of [...text.split("\n"), ""]) {
    const depth = l.length - l.trimStart().length;
    const m = PIECE.exec(l);
    if (m === null && at !== null && depth > at.depth) {
      if (!l.trimStart().startsWith("⚑")) at.parts.push(l.trim());
      continue;
    }
    if (at !== null) out.set(at.anchor, at.parts.join("\n"));
    at = null;
    if (m === null) continue;
    const [head = "", ...words] = l.split(": ");
    const facts = head
      .split(" · ")
      .flatMap((f) => [BOX.exec(f)?.[1] ?? (FIT_FACT.test(f) ? f : null)].filter((x) => x !== null));
    at = { anchor: m[2] ?? "", depth, parts: [...facts, words.join(": ")] };
  }
  return out;
}

export type Place = { readonly x: number; readonly y: number };

/** A piece line's place on the slide, by its anchor. */
export function placesOf(text: string): Map<string, Place> {
  const out = new Map<string, Place>();
  for (const m of text.matchAll(/^ *\{([a-z0-9]+)\} .*? · x ([\d.-]+) y ([\d.-]+) /gmu))
    out.set(m[1] ?? "", { x: Number(m[2]), y: Number(m[3]) });
  return out;
}

/** A fault of two boxes one over the other: its size is read off the boxes the file holds, with no words measured. */
const BOXES = /\boverlapping it by \d+\.\d\d × \d+\.\d\d in\b/u;

/**
 * How far a fault that names the move clearing it can have grown by a save, its piece's words and box size as they
 * were in `was`: the distance the piece moved against that move (its words measured again change nothing else); null
 * where its fit facts changed or the fault names no move, so its whole growth counts. It counts whole too for two
 * boxes one over the other, whose overlap no measuring changes: a move across the side that cleared it, or of the
 * other box, deepens it with no step against the move that clears it now.
 */
export function moveAllowance(was: string, now: string): (key: string, text: string) => number | null {
  return allowanceFrom(fitsOf(was), placesOf(was), now);
}

/** moveAllowance against fit facts and places kept from before, as ao open's record keeps them. */
export function allowanceFrom(
  before: ReadonlyMap<string, string>,
  from: ReadonlyMap<string, Place>,
  now: string,
): (key: string, text: string) => number | null {
  const after = fitsOf(now);
  const to = placesOf(now);
  return (key, text) => {
    const anchor = key.split(">")[0] ?? "";
    const a = from.get(anchor);
    const b = to.get(anchor);
    const side = /\b(up|down|left|right) \d+\.\d\d in clears it/u.exec(text)?.[1];
    if (a === undefined || b === undefined || side === undefined || BOXES.test(text)) return null;
    if (!before.has(anchor) || before.get(anchor) !== after.get(anchor)) return null;
    const against = { up: b.y - a.y, down: a.y - b.y, left: b.x - a.x, right: a.x - b.x }[side as "up"];
    return Math.max(0, against);
  };
}
