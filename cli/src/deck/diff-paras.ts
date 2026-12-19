// The paragraphs of one box, a piece's or the notes', compared with the base: changed words (doc.edit) and marks
// (doc.format), a changed indent (deck.bullets level), a line moved within the box or in from another (deck.bullets
// move), new lines (doc.insert, one call a run of them) and lines gone from the whole folder (doc.delete).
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
}

const first = (s: string): string => s.split(/\s+/u).slice(0, 8).join(" ");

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

function wordsAndLevel(c: BoxCtx, x: ParaNode, b: ParaBase, out: Change[]): void {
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
  // A level and a move run after the save's word edits, so they expect the words as the line leaves them.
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
    const blocks = run.map((x) => ({ text: x.text, level: x.level }));
    const line = run[0]?.line ?? null;
    const lines = run.map((x) => x.line);
    const what = `${run.length === 1 ? "a line" : `${run.length} lines`} added ${p.where === "into" ? "to its box" : `${p.where} {${p.to}}`}: ${q(run.map((x) => x.text).join(" / "))}`;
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
  now: readonly ParaNode[],
  problems: Problem[],
): Change[] {
  const out: Change[] = [];
  if (!c.whole) {
    for (const x of now) {
      if (x.anchor === null) continue;
      const b = c.paras.get(x.anchor);
      if (b === undefined)
        problems.push({
          at: { file: c.file, line: x.line },
          why: `{${x.anchor}} is no paragraph of this deck: write a new line with no anchor`,
        });
      else wordsAndLevel(c, x, b, out);
    }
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
