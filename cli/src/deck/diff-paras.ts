// The paragraphs of one box, a piece's or the notes', compared with the base: changed words (doc.edit) and marks
// (doc.format), a changed indent (deck.bullets level), a line moved within the box or in from another (deck.bullets
// move), new lines (doc.insert, one call a run of them) and lines gone from the whole folder (doc.delete). The bullet
// the folder writes, typed at the start of a line whose words did not start with it, is the line's bullet: a line that
// drew none or a number is given it (deck.style), as a new line written so is drawn with it; a line written with no
// bullet where its deck draws one (ParaNode.unbulleted) has it taken off, and a new one is written with none. A line of
// a numbered list (ParaNode.number) that draws no number, or one of a list that starts otherwise, is given it.
import { allPieces, wordEdit, type ListNumber, type ParaNode, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { change, q, type Change, type Problem } from "./change.ts";
import { withEmphasis } from "./emphasis.ts";
import { wordsChanged } from "./links.ts";

/** Where a paragraph sits in the base: its box, its slide, its words and level, and its place in the box. */
export interface ParaBase {
  readonly box: string;
  readonly slide: string;
  readonly text: string;
  readonly level: number;
  readonly index: number;
  /** Whether it draws a bullet. */
  readonly drawn: boolean;
  /** Its number, where the deck draws one. */
  readonly number: ListNumber | null;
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

/** Every anchored paragraph of the base, by anchor, from the base's slide files; `bullets` those drawn, by anchor. */
export function parasOf(
  docs: ReadonlyMap<string, { readonly slide: string; readonly doc: SlideDoc }>,
  bullets: ReadonlyMap<string, string>,
): Map<string, ParaBase> {
  const out = new Map<string, ParaBase>();
  for (const { slide, doc } of docs.values()) {
    const add = (box: string, paras: readonly PieceNode["paras"][number][]): void =>
      paras.forEach((x, index) => {
        if (x.anchor !== null)
          out.set(x.anchor, {
            box,
            slide,
            text: x.text,
            level: x.level,
            index,
            drawn: bullets.has(x.anchor),
            number: x.number,
          });
      });
    for (const p of allPieces(doc.pieces)) add(p.anchor ?? "", p.paras);
    if (doc.notes?.anchor != null) add(doc.notes.anchor, doc.notes.paras);
  }
  return out;
}

export const firstWords = (s: string): string => s.split(/\s+/u).slice(0, 8).join(" ");

/** The bullet the guide writes a line with, `{anchor} • words`, wherever the deck draws one. */
export const BULLET = "•";
const MARK = `${BULLET} `;

/** Words written after a piece's `: ` with a bullet before them, and those words. */
export const typedBullet = (text: string): { readonly bullet: boolean; readonly words: string } =>
  text.startsWith(MARK) ? { bullet: true, words: text.slice(MARK.length) } : { bullet: false, words: text };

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

/** A number a write can ask a list to start with: figures or a letter; `i.` starts a roman list, which none can. */
const STARTS = /^(?:[1-9]\d{0,2}|[a-hj-z])[.)]$/u;

/** The number a change starts its line's list with, and that line's anchor; null for any other change. */
export function numberGiven(c: Change): { readonly anchor: string; readonly first: string } | null {
  const first = (c.op["set"] as Readonly<Record<string, unknown>> | undefined)?.["bullet"];
  if (typeof first !== "string" || !STARTS.test(first)) return null;
  const anchor = bulletSet(c, first);
  return anchor === null ? null : { anchor, first };
}

/**
 * The number a line's list starts with: the one its first line is written with, or, where that line still shows the
 * number the deck drew for it, the one the deck starts that list with, so a list that lost its first line starts as it did.
 */
function startOf(n: ListNumber, paras: BoxCtx["paras"]): string {
  const led = n.led === null ? undefined : paras.get(n.led)?.number;
  return led != null && led.mark === n.first ? led.first : n.first;
}

/** What a new line asks its bullet to be, beside its words: one, none, or its list's number; nothing for its level's own. */
export function bulletAsked(x: ParaNode, paras: BoxCtx["paras"] = new Map()): { readonly bullet?: string } {
  if (x.unbulleted) return { bullet: "none" };
  if (x.bulleted === true) return { bullet: BULLET };
  const first = x.number === null ? "" : startOf(x.number, paras);
  return STARTS.test(first) ? { bullet: first } : {};
}

/** A bullet, a number or none set on one paragraph, named by its own anchor or its piece's. */
export function bulletChange(
  at: Change["at"],
  a: string,
  to: string,
  said: string,
  expect: string,
  slide: string,
): Change {
  const op = { set: { bullet: to }, targets: [{ anchor: a, expect }], departure: true };
  return change(at, `{${a}} ${said}`, "deck.style", op, [a], slide);
}

/** What the save sets a standing line's bullet to; null where it stays. `typed`: the folder's bullet typed on it. */
function bulletTo(c: BoxCtx, x: ParaNode, b: ParaBase, typed: boolean): string | null {
  if (typed) return b.drawn && b.number === null ? null : BULLET;
  if (x.number === null) return x.unbulleted && b.drawn ? "none" : null;
  const first = startOf(x.number, c.paras);
  return first === b.number?.first || !STARTS.test(first) ? null : first;
}

/** A dash or a star typed before a line's words for its bullet, as Markdown writes one. */
const DASH = /^[-*] (?=\S)/u;

/** A line's words without the bullet or the dash typed before them. */
export const bulletOff = (text: string): string => (text.startsWith(MARK) ? text.slice(MARK.length) : text.replace(DASH, ""));

/**
 * Whether a line's words start with a bullet where its words before the save did not: the one the folder writes, or a
 * dash, but in a box that has lines whose words start with one.
 */
const marked = (x: ParaNode, b: ParaBase | undefined, dashes: boolean): boolean =>
  b !== undefined && !b.text.startsWith(MARK) && (x.text.startsWith(MARK) || (!dashes && DASH.test(x.text)));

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
            `{${a}}: ${wordsChanged(b.text, x.text)}`,
            "doc.edit",
            { anchor: a, ...wordEdit(b.text, x.text) },
            [a],
            c.slide,
          ),
          carries: [a],
        },
      ]),
    );
  // A bullet goes before the save's word edits (TOOL_ORDER), so it expects the words the line had; a level and a move
  // go after them, and expect the words as the line leaves them.
  const to = bulletTo(c, x, b, bullet);
  if (to !== null) {
    const given = `given its ${to === BULLET ? "bullet" : `number, ${x.number?.mark ?? to}`}`;
    out.push(bulletChange(at, a, to, to === "none" ? "drawn with no bullet" : given, firstWords(b.text), c.slide));
  }
  if (x.level !== b.level)
    out.push({
      ...change(
        at,
        `{${a}} to level ${x.level}`,
        "deck.bullets",
        { level: a, to: x.level, expect: firstWords(x.text), alone: true },
        [a],
        c.slide,
      ),
      waits: [a],
    });
}

/** Whether a line draws a bullet, and no number. */
const dotted = (b: ParaBase | undefined): boolean => b?.drawn === true && b.number === null;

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
  const joined = new Set<string>();
  now.forEach((x, k) => {
    const b = x.anchor === null ? undefined : c.paras.get(x.anchor);
    if (b === undefined || (b.box === c.box && !ownMoved.has(k))) return;
    const a = x.anchor ?? "";
    const p = placeOf(now, k, c.box, settled);
    // A line is its paragraph alone: the deeper lines under it have their own places in the file.
    const op = { move: [a], expect: [firstWords(x.text)], [p.where]: p.to, alone: true };
    const by = c.paras.get(p.to);
    // A plain line takes the bullet of the lines it is moved among, which its own line does not show.
    const joins = b.box !== c.box && !c.notes && !b.drawn && x.bulleted !== true && (joined.has(p.to) || (by?.box === c.box && dotted(by)));
    if (joins) joined.add(a);
    const where = `${p.where === "into" ? "into its box" : `${p.where} {${p.to}}`}${joins ? ", with a bullet as the lines there have" : ""}`;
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
      ...(c.notes ? {} : bulletAsked(x, c.paras)),
    }));
    const line = run[0]?.line ?? null;
    const lines = run.map((x) => x.line);
    const bare = blocks.filter((b) => b.bullet === "none").length;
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
  const dashes = base.some((x) => DASH.test(x.text));
  // The notes draw no bullet: a dash typed before their words goes, as on a new line of them.
  const typed = written.map((x) => marked(x, baseOf(x), dashes) && !(c.notes && x.text.startsWith(MARK)));
  const now = written.map((x, k) => (typed[k] === true ? { ...x, text: bulletOff(x.text) } : x));
  if (!c.whole) {
    now.forEach((x, k) => {
      if (x.anchor === null) return;
      const b = baseOf(x);
      if (b === undefined)
        problems.push({
          at: { file: c.file, line: x.line },
          why: `{${x.anchor}} is no paragraph of this deck: write a new line with no anchor`,
        });
      else wordsAndLevel(c, x, b, typed[k] === true && !c.notes, out);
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
          { anchor: x.anchor, expect: x.text, alone: true },
          [x.anchor],
          c.slide,
        ),
      );
  return out;
}
