// The paragraphs of one box, a piece's or the notes', compared with the base: changed words (doc.edit) and marks
// (doc.format), a changed indent (deck.bullets level), a line moved within the box or in from another (deck.bullets
// move), new lines (doc.insert, one call a run of them) and lines gone from the whole folder (doc.delete). The bullet
// the folder writes, typed at the start of a line whose words did not start with it, is the line's bullet: a line that
// drew none is given it (deck.style), as a new line written so is drawn with it; a line written with no bullet where
// its deck draws one (ParaNode.unbulleted) has it taken off, and a new one is written with none.
import { wordEdit, type ParaNode } from "@agentic-office/service/ao/deck";
import { beforeAfter, change, q, type Change, type Problem } from "./change.ts";
import { withEmphasis } from "./emphasis.ts";

/** Where a paragraph sits in the base: its box, its slide, its words and level, and its place in the box. */
export interface ParaBase {
  readonly box: string;
  readonly slide: string;
  readonly text: string;
  readonly level: number;
  readonly index: number;
  /** Whether it draws a bullet. */
  readonly drawn: boolean;
}

export interface BoxCtx {
  readonly file: string;
  readonly slide: string;
  /** The box's anchor: a piece's or the notes'. */
  readonly box: string;
  /** Every anchored paragraph of the deck as the base holds it. */
  readonly paras: ReadonlyMap<string, ParaBase>;
  /** Anchored paragraphs that are on no line of the folder now. */
  readonly gone: ReadonlySet<string>;
  /** The box is a new slide's or the piece is going: its lines are not written one by one. */
  readonly whole: boolean;
  /** The box is the notes', whose lines draw no bullet the folder writes: a typed one is words. */
  readonly notes: boolean;
}

const first = (s: string): string => s.split(/\s+/u).slice(0, 8).join(" ");

/** The bullet the guide writes a line with, `{anchor} • words`, wherever the deck draws one. */
export const BULLET = "•";
const MARK = `${BULLET} `;

/** The line a change sets the bullet of to `to` and nothing else, by its anchor; null for any other change. */
function bulletSet(c: Change, to: string): string | null {
  const set = c.op["set"] as Readonly<Record<string, unknown>> | undefined;
  const only = set !== undefined && set["bullet"] === to && Object.keys(set).length === 1;
  return c.tool === "deck.style" && only ? (c.anchors[0] ?? null) : null;
}

/** The line a change gives that bullet, by its anchor; null for any other change. */
export const bulletGiven = (c: Change): string | null => bulletSet(c, BULLET);

/** The line a change takes its bullet off, by its anchor; null for any other change. */
export const bulletTaken = (c: Change): string | null => bulletSet(c, "none");

/** Whether a line's words start with the bullet the folder writes where its words before the save did not. */
const marked = (x: ParaNode, b: ParaBase | undefined): boolean =>
  b !== undefined && x.text.startsWith(MARK) && !b.text.startsWith(MARK);

/** The longest run of base places that already stand in order; the rest of the box's own lines moved. */
export function keptInOrder(indices: readonly number[]): Set<number> {
  const tails: number[] = [];
  const prev: number[] = [];
  indices.forEach((v, i) => {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((indices[tails[mid] ?? 0] ?? 0) < v) lo = mid + 1;
      else hi = mid;
    }
    prev[i] = lo > 0 ? (tails[lo - 1] ?? -1) : -1;
    tails[lo] = i;
  });
  const out = new Set<number>();
  let k = tails.at(-1) ?? -1;
  while (k >= 0) {
    out.add(k);
    k = prev[k] ?? -1;
  }
  return out;
}

/**
 * Where a moved or new line goes: after the anchored line above it, before the one below that `settled` says is in
 * the box already, or into the box.
 */
function placeOf(
  now: readonly ParaNode[],
  k: number,
  box: string,
  settled: (j: number) => boolean = () => true,
): { readonly where: "after" | "before" | "into"; readonly to: string } {
  for (let j = k - 1; j >= 0; j--) {
    const a = now[j]?.anchor;
    if (a !== null && a !== undefined) return { where: "after", to: a };
  }
  for (let j = k + 1; j < now.length; j++) {
    const a = now[j]?.anchor;
    if (a !== null && a !== undefined && settled(j)) return { where: "before", to: a };
  }
  return { where: "into", to: box };
}

function wordsAndLevel(c: BoxCtx, x: ParaNode, b: ParaBase, bullet: boolean, out: Change[]): void {
  const a = x.anchor ?? "";
  const at = { file: c.file, line: x.line };
  // The edit carries the line's words, which its level and its move wait for (waits.ts).
  if (x.text !== b.text)
    out.push(
      ...withEmphasis(at, a, c.slide, [b.text, x.text], [
        {
          ...change(
            at,
            `{${a}}: ${beforeAfter(b.text, x.text)}`,
            "doc.edit",
            { anchor: a, ...wordEdit(b.text, x.text) },
            [a],
            c.slide,
          ),
          carries: [a],
        },
      ]),
    );
  // A bullet, a level and a move run after the save's word edits, so they expect the words as the line leaves them.
  const to = bullet && !b.drawn ? BULLET : x.unbulleted && b.drawn ? "none" : null;
  if (to !== null)
    out.push({
      ...change(
        at,
        to === BULLET ? `{${a}} given its bullet` : `{${a}} drawn with no bullet`,
        "deck.style",
        {
          set: { bullet: to },
          targets: [{ anchor: a, expect: first(x.text) }],
          departure: true,
        },
        [a],
        c.slide,
      ),
      waits: [a],
    });
  if (x.level !== b.level)
    out.push({
      ...change(
        at,
        `{${a}} to level ${x.level}`,
        "deck.bullets",
        { level: a, to: x.level, expect: first(x.text), alone: true },
        [a],
        c.slide,
      ),
      waits: [a],
    });
}

function moves(c: BoxCtx, now: readonly ParaNode[], out: Change[]): void {
  const own = now
    .map((x, k) => ({ x, k, b: x.anchor === null ? undefined : c.paras.get(x.anchor) }))
    .filter((e) => e.b !== undefined && e.b.box === c.box);
  const kept = keptInOrder(own.map((e) => e.b?.index ?? 0));
  const ownMoved = new Set(own.filter((_, i) => !kept.has(i)).map((e) => e.k));
  // A move goes before a line below only once that line is in the box: a line moving in later is not there yet.
  const settled = (j: number): boolean => {
    const a = now[j]?.anchor;
    return a != null && c.paras.get(a)?.box === c.box && !ownMoved.has(j);
  };
  now.forEach((x, k) => {
    const b = x.anchor === null ? undefined : c.paras.get(x.anchor);
    if (b === undefined || (b.box === c.box && !ownMoved.has(k))) return;
    const a = x.anchor ?? "";
    const p = placeOf(now, k, c.box, settled);
    const op = { move: [a], expect: [first(x.text)], [p.where]: p.to };
    const where = p.where === "into" ? "into its box" : `${p.where} {${p.to}}`;
    out.push({
      ...change({ file: c.file, line: x.line }, `{${a}} moved ${where}`, "deck.bullets", op, [a, p.to], c.slide),
      waits: [a],
    });
  });
}

function inserts(c: BoxCtx, now: readonly ParaNode[], out: Change[]): void {
  for (let k = 0; k < now.length;) {
    if (now[k]?.anchor !== null) {
      k++;
      continue;
    }
    let end = k;
    while (end < now.length && now[end]?.anchor === null) end++;
    const run = now.slice(k, end);
    const p = placeOf(now, k, c.box);
    const where = p.where === "into" ? "end" : p.where;
    const blocks = run.map((x) => ({
      text: x.text,
      level: x.level,
      ...(x.unbulleted && !c.notes ? { bullet: "none" } : {}),
    }));
    const line = run[0]?.line ?? null;
    const lines = run.map((x) => x.line);
    const bare = blocks.filter((b) => "bullet" in b).length;
    const unmarked =
      bare === 0
        ? ""
        : run.length === 1
          ? ", with no bullet, as written"
          : bare === run.length
            ? ", with no bullets, as written"
            : `, ${bare} of them with no bullet, as written`;
    const what = `${run.length === 1 ? "a line" : `${run.length} lines`} added ${p.where === "into" ? "to its box" : `${p.where} {${p.to}}`}${unmarked}: ${q(run.map((x) => x.text).join(" / "))}`;
    out.push(
      change(
        { file: c.file, line, lines },
        what,
        "doc.insert",
        { anchor: p.to, where, blocks },
        [p.to],
        c.slide,
      ),
    );
    k = end;
  }
}

/** The changes of one box's paragraphs; `base` is its paragraphs in the base, in order. */
export function boxChanges(
  c: BoxCtx,
  base: readonly ParaNode[],
  written: readonly ParaNode[],
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  const baseOf = (x: ParaNode): ParaBase | undefined =>
    x.anchor === null ? undefined : c.paras.get(x.anchor);
  const typed = written.map((x) => !c.notes && marked(x, baseOf(x)));
  const now = written.map((x, k) => (typed[k] === true ? { ...x, text: x.text.slice(MARK.length) } : x));
  if (!c.whole) {
    now.forEach((x, k) => {
      if (x.anchor === null) return;
      const b = baseOf(x);
      if (b === undefined)
        problems.push({
          at: { file: c.file, line: x.line },
          why: `{${x.anchor}} is no paragraph of this deck: write a new line with no anchor`,
        });
      else wordsAndLevel(c, x, b, typed[k] === true, out);
    });
    moves(
      c,
      now.filter((x) => x.anchor === null || c.paras.has(x.anchor)),
      out,
    );
  }
  inserts(c, now, out);
  for (const x of base)
    if (x.anchor !== null && c.gone.has(x.anchor) && !c.whole)
      out.push(
        change(
          { file: c.file, line: x.line },
          `{${x.anchor}} deleted: ${q(x.text)}`,
          "doc.delete",
          { anchor: x.anchor, expect: x.text },
          [x.anchor],
          c.slide,
        ),
      );
  return out;
}
