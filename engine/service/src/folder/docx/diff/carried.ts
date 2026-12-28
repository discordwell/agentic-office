// Words that go from one line to another in a save: a paragraph cut in two, two made one, a sentence taken to another
// paragraph. Both lines save or both wait, or the file would lose the words, or hold them twice. A line made or taken
// out beside a changed one need only share most of what the one lost and the other gained, as a cut's second half may
// be reworded; any other two lines share SURE words in a row, too, or all the words of a new line that has fewer.
import type { FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import { untyped } from "./line.ts";
import type { Collect } from "./collect.ts";
import { wordsOf } from "./repair.ts";
import { isOwn, type Seq } from "./seq.ts";

/** So many words in a row, gone from one line and new on another, went from the one to the other. */
const SURE = 4;
/** A refused line as typed: the anchor it starts with, its [ ], and its words. */
const REFUSED = /^(?:\{(\w+)\}\s*)?(?:\[[^\]]*\]\s*)?(.*)$/su;

/** An anchor in a refused line. */
const NAMED = /\{([0-9a-z]{6})\}/gu;

/** A line of the save, or a block whose line it took out: the words it lost and gained. */
interface Line {
  readonly on: { readonly at: LineAt } | { readonly gone: AnchorId };
  readonly place: number;
  /** A line the folder had and has; else one made or taken out. */
  readonly stays: boolean;
  readonly row: boolean;
  readonly lost: readonly string[];
  readonly gained: readonly string[];
}

const split = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

/** What two readings of a line have between the words they start and end with alike. */
function between(was: readonly string[], now: readonly string[]): Pick<Line, "lost" | "gained"> {
  const most = Math.min(was.length, now.length);
  let a = 0;
  while (a < most && was[a] === now[a]) a++;
  let z = 0;
  while (z < most - a && was.at(-1 - z) === now.at(-1 - z)) z++;
  return { lost: was.slice(a, was.length - z), gained: now.slice(a, now.length - z) };
}

/** The parser's refused lines, which no entry stands for: the block each names, and its words after its [ ]. */
function unread(
  view: BaseView,
  parsed: readonly FolderProblem[],
  has: (at: LineAt) => boolean,
): { readonly at: LineAt; readonly base: BaseEntry | null; readonly words: string }[] {
  return parsed.flatMap(({ at, wrote }) => {
    if (at === null || !has(at)) return [];
    const [, a, words = ""] = REFUSED.exec(wrote ?? "") ?? [];
    return [{ at, base: view.entries.get(a as AnchorId) ?? null, words }];
  });
}

/** The lines of a sequence in order, the parser's refused ones too, each block taken out after the line above it. */
function linesOf(view: BaseView, seq: Seq, parsed: readonly FolderProblem[]): Line[] {
  // Where each line has a block and each block its line, words go between the lines that changed alone.
  const own = seq.entries.filter((e) => e.base !== null).length;
  const whole = own === seq.entries.length && own === (view.groups.get(seq.group) ?? []).length && parsed.every((p) => p.at === null);
  const entries = whole ? seq.entries.filter((e) => !isOwn(e)) : seq.entries;
  const files = (view.files.get(seq.group) ?? []).map((f) => f.path);
  const placeOf = (at: LineAt): number => files.indexOf(at.file) * 1_000_000 + at.line;
  const read = new Set(whole ? [] : seq.entries.map((e) => placeOf(e.line.at)));
  const places = new Map<AnchorId, number>();
  const line = (at: LineAt, base: BaseEntry | null, now: string, row: boolean, same = false): Line => {
    if (base !== null) places.set(base.anchor, placeOf(at));
    if (same) return { on: { at }, place: placeOf(at), stays: true, row, lost: [], gained: [] };
    const was = base === null ? [] : split(wordsOf(base.line));
    return { on: { at }, place: placeOf(at), stays: base !== null, row, ...between(was, split(now)) };
  };
  const has = (at: LineAt): boolean => files.includes(at.file) && !read.has(placeOf(at));
  const wrote = [
    ...entries.map((e) => {
      const same = e.base !== null && untyped(e.line, e.base.line);
      return line(e.line.at, e.base, same ? "" : wordsOf(e.line), e.line.kind === "row", same);
    }),
    ...unread(view, parsed, has).map((p) => line(p.at, p.base, p.words, false)),
  ];
  let above = -1;
  const gone = (whole ? [] : (view.groups.get(seq.group) ?? [])).flatMap((b): Line[] => {
    const at = places.get(b.anchor);
    above = at ?? above;
    if (at !== undefined) return [];
    const row = b.line.kind === "row";
    // A row's words, and each of its paragraphs', which may be all that another line gained.
    const parts = b.line.kind === "row" ? b.line.cells.flat().map(tokensMatchText) : [];
    return [wordsOf(b.line), ...(parts.length > 1 ? parts : [])].map((words) => ({
      on: { gone: b.anchor },
      place: above + 0.5,
      stays: false,
      row,
      lost: split(words),
      gained: [],
    }));
  });
  return [...wrote, ...gone].sort((a, b) => a.place - b.place);
}

/** Whether most of the words one lost are words the other gained, and more than one, or all of a line. */
function mostly(lost: readonly string[], gained: readonly string[]): boolean {
  const left = [...gained];
  const shared = lost.filter((w) => {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    return k >= 0;
  }).length;
  const least = Math.min(lost.length, gained.length);
  return shared > 0 && shared * 2 >= least && (shared > 1 || least === 1);
}

/** Each line made or taken out with the nearest line that stays above it and below it, where words went between. */
function beside(lines: readonly Line[]): [Line, Line][] {
  const went = (a: Line, b: Line): boolean => mostly(a.lost, b.gained) || mostly(b.lost, a.gained);
  return lines.flatMap((l, k) => {
    if (l.stays || l.row) return [];
    const near = [lines.slice(0, k).findLast((s) => s.stays), lines.slice(k + 1).find((s) => s.stays)];
    return near.flatMap((s): [Line, Line][] =>
      s !== undefined && !s.row && went(s, l) ? [[s, l]] : [],
    );
  });
}

/** Each SURE words in a row of a stretch, once; a shorter stretch is one run where it stands for a `whole` line. */
const runs = (words: readonly string[], whole: boolean): Set<string> =>
  new Set(
    words.length < SURE
      ? whole && words.length > 0
        ? [words.join(" ")]
        : []
      : words.slice(SURE - 1).map((_, k) => words.slice(k, k + SURE).join(" ")),
  );

/**
 * Each line with another that gained most of a stretch it lost, or whose new stretch is mostly what it lost; a new line
 * of a word or two only where it is all another lost.
 */
function apart(lines: readonly Line[]): [Line, Line][] {
  const gained = new Map<string, Line[]>();
  for (const l of lines)
    for (const r of runs(l.gained, !l.stays && !l.row))
      gained.set(r, [...(gained.get(r) ?? []), l]);
  return lines.flatMap((l) => {
    const shared = new Map<Line, number>();
    for (const r of runs(l.lost, true))
      for (const o of gained.get(r) ?? []) if (o !== l) shared.set(o, (shared.get(o) ?? SURE - 1) + 1);
    return [...shared].flatMap(([o, n]): [Line, Line][] =>
      n * 2 >= Math.min(l.lost.length, o.gained.length) ? [[l, o]] : [],
    );
  });
}

/** The blocks and cell paragraphs a line of the agent's still holds. */
function heldBy(seqs: readonly Seq[]): Set<string | null> {
  return new Set(
    seqs.flatMap((s) =>
      s.entries.flatMap((e) => [
        (e.base ?? e.from)?.anchor ?? null,
        ...(e.line.kind === "row" ? (e.line.ids ?? []).flat() : []),
      ]),
    ),
  );
}

/** Ties the lines words went between, over every sequence: what a save writes together or not at all. */
export function tieCarried(
  view: BaseView,
  seqs: readonly Seq[],
  parsed: readonly FolderProblem[],
  out: Collect,
): void {
  const each = seqs.map((s) => linesOf(view, s, parsed));
  for (const [a, b] of [...each.flatMap(beside), ...apart(each.flat())]) {
    if ("at" in a.on && "at" in b.on) out.joined.push([a.on.at, b.on.at]);
    else if ("gone" in a.on && "at" in b.on) out.follows.push([a.on.gone, b.on.at]);
    else if ("at" in a.on && "gone" in b.on) out.follows.push([b.on.gone, a.on.at]);
  }
  // A refused line that names a paragraph no line holds any more is that one, however few its words.
  const refused = [
    ...seqs.flatMap((s) => s.entries.flatMap((e) => (e.refused ? [e.line] : []))),
    ...parsed.flatMap(({ at, wrote }) =>
      at === null
        ? []
        : [...(wrote ?? "").matchAll(NAMED)].map((m) => ({ at, anchor: m[1] as AnchorId })),
    ),
  ];
  const held = refused.length === 0 ? new Set() : heldBy(seqs);
  for (const { at, anchor } of refused)
    if (anchor !== "new" && !held.has(anchor)) out.follows.push([anchor, at]);
}
