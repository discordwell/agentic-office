// A paragraph moved whole, as Word writes it: its runs inside w:moveFrom where it stood and their copies inside w:moveTo
// where it goes, the mark of each half a move's too, and each half in a move range whose shared w:name links the two
// (ECMA-376 17.13.5.21 to 17.13.5.28). Rejected, the paragraph stands where it stood, its bookmarks and comments never
// moved. Accepted, they go with the words to the new place (decide.ts), since a file holds a bookmark's name once.
import type { TurnStamp } from "@agentic-office/types";
import { attr, child, children, type Named } from "../../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";
import { closeRevision, openRevision, type W } from "./xml.ts";

const REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);
/** What of a paragraph goes in a move: its runs, and the elements around runs that are no change. */
const MOVED = new Set(["w:r", "w:smartTag", "w:customXml", "w:dir", "w:bdo"]);
/** A link stands around a move's elements, which hold its runs: no change holds a link. */
const LINK = "w:hyperlink";
/** What stands between them and stays: its properties, proofing marks, and the ends of bookmarks and ranges. */
const BESIDE = new Set(["w:pPr", "w:proofErr"]);
/** The ends of what spans a paragraph's words, by the element's name less its Start or End. */
const RANGES = new Set(["w:bookmark", "w:commentRange", "w:perm"]);

const rangeOf = (name: string): string => name.replace(/(?:Start|End)$/u, "");
const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The elements of paragraph `p` that go in a move, a link's among them, by the element they stand in. */
function movedIn(n: Named, p: number): number[][] {
  const kids = children(n, p);
  const links = kids.filter((c) => n.name[c] === LINK);
  return [kids, ...links.map((c) => children(n, c))];
}

/** Whether paragraph `p` moves whole: its words in runs and links alone, none of them in a pending change. */
export function movesWhole(n: Named, p: number): boolean {
  const all = movedIn(n, p);
  const plain = all.flat().every((c) => {
    const name = n.name[c] ?? "";
    const linked = name === LINK && n.t.parent[c] === p;
    return linked || MOVED.has(name) || BESIDE.has(name) || RANGES.has(rangeOf(name));
  });
  if (!plain || !all.flat().some((c) => MOVED.has(n.name[c] ?? ""))) return false;
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) if (REVISIONS.has(n.name[i] ?? "")) return false;
  return true;
}

/** Whether paragraph `p` moves whole with what stands on its words: no bookmark or comment of it reaches past it. */
export function movesMarked(n: Named, p: number): boolean {
  if (!movesWhole(n, p)) return false;
  const all = halfOf(n, p, new Set());
  return whole(n, all).length === all.marks.length;
}

/** The start or the end of the range of one half of the move `name`; its w:id names no revision. */
export function moveRange(
  w: W,
  side: "From" | "To",
  edge: "Start" | "End",
  id: number,
  name: string,
  stamp: TurnStamp,
): string {
  const { author, date } = stamp;
  const own = edge === "End" ? { id: `${id}` } : { id: `${id}`, author, date, name };
  return `<${w.el(`move${side}Range${edge}`)}${w.attrs(own)}/>`;
}

const ENDS = new Set(["w:moveFromRangeEnd", "w:moveToRangeEnd", "w:commentRangeEnd"]);

/**
 * The offset after block `el`, and after the ends of the move and comment ranges that end with it: what goes there did
 * not move, and nobody spoke of it.
 */
export function afterMoved(n: Named, el: number): number {
  const beside = children(n, n.t.parent[el] ?? -1);
  let last = beside.indexOf(el);
  while (ENDS.has(n.name[beside[last + 1] ?? -1] ?? "")) last += 1;
  return elementRange(n.t, beside[last] ?? el).to;
}

/**
 * The splices that mark what paragraph `p` holds moved away under `name`; its mark is the caller's (markFor), and with
 * `stays`, where the paragraph is left empty, no part of the move.
 */
export function movedAway(
  n: Named,
  p: number,
  name: string,
  w: W,
  ids: RevisionIds,
  stamp: TurnStamp,
  stays = false,
): XmlSplice[] {
  const t = n.t;
  const id = ids.unrecorded();
  const pPr = child(n, p, "w:pPr");
  const start = pPr < 0 ? (t.start[p + 1] ?? 0) : elementRange(t, pPr).to;
  const close = t.pair[p] ?? p;
  const out: XmlSplice[] = [
    { from: start, to: start, text: moveRange(w, "From", "Start", id, name, stamp) },
  ];
  for (const kids of movedIn(n, p))
    kids.forEach((c, k) => {
      if (!MOVED.has(n.name[c] ?? "")) return;
      const { from, to } = elementRange(t, c);
      const beside = (j: number): boolean => MOVED.has(n.name[kids[j] ?? -1] ?? "");
      if (!beside(k - 1)) out.push({ from, to: from, text: openRevision(w, "moveFrom", ids, stamp) });
      if (!beside(k + 1)) out.push({ from: to, to, text: closeRevision(w, "moveFrom") });
    });
  const end = moveRange(w, "From", "End", id, name, stamp);
  const from = t.start[close] ?? 0;
  // The range ends after a paragraph that goes, before anything the batch puts there.
  if (stays) out.push({ from, to: from, text: end });
  else
    out.push({ from, to: t.start[close + 1] ?? t.source.length, text: `${tokenText(t, close)}${end}` });
  return out;
}

/** What stands at an offset of a moved paragraph's words: an end of a range, or a comment's reference run. */
interface Mark {
  readonly el: number;
  readonly at: number;
  /** Its range's name and w:id, the same for a comment's reference. */
  readonly key: string;
}

interface Half {
  readonly words: string;
  /** Its paragraph shows words the move does not hold. */
  readonly others: boolean;
  readonly marks: readonly Mark[];
  /** Each run of the half's words, with the offsets it starts and ends at. */
  readonly runs: readonly { readonly el: number; readonly from: number; readonly to: number }[];
}

const SIGN = new Set(["w:tab", "w:ptab", "w:br", "w:cr", "w:noBreakHyphen", "w:softHyphen"]);

/** A run's words and signs, a sign as one letter of its own name. */
function wordsOf(n: Named, run: number): string {
  return children(n, run)
    .map((c) => {
      const name = n.name[c] ?? "";
      if (name === "w:t" || name === "w:delText")
        return n.t.kind[c] === TOKEN.empty
          ? ""
          : n.t.source.slice(n.t.start[c + 1] ?? 0, n.t.start[n.t.pair[c] ?? c] ?? 0);
      return SIGN.has(name) ? "\u0000" : "";
    })
    .join("");
}

/** The words of one half of a move in paragraph `p`, those of the runs in its elements `halves`, and what stands there. */
function halfOf(n: Named, p: number, halves: ReadonlySet<number>): Half {
  const marks: Mark[] = [];
  const runs: { el: number; from: number; to: number }[] = [];
  let words = "";
  let others = false;
  const run = (c: number, inside: boolean): void => {
    const own = wordsOf(n, c);
    const reference = child(n, c, "w:commentReference");
    const [from, to] = [words.length, words.length + own.length];
    if (reference >= 0 && own === "")
      marks.push({ el: c, at: from, key: `w:comment|${attr(n, reference, "w", "id") ?? ""}` });
    else if (!inside) others ||= own !== "";
    else {
      runs.push({ el: c, from, to });
      words += own;
    }
  };
  const visit = (el: number, inside: boolean): void => {
    for (const c of children(n, el)) {
      const name = n.name[c] ?? "";
      const range = rangeOf(name);
      if (name === "w:r") run(c, inside);
      else if (RANGES.has(range))
        marks.push({
          el: c,
          at: words.length,
          key: `${range.replace("Range", "")}|${attr(n, c, "w", "id") ?? ""}`,
        });
      else if (name !== "w:pPr") visit(c, inside || halves.has(c));
    }
  };
  visit(p, false);
  return { words, others, marks, runs };
}

/** One half of a move in one paragraph: the paragraph, and the elements that hold the half's runs. */
export interface MoveHalf {
  readonly p: number;
  readonly halves: ReadonlySet<number>;
}

/** What a move accepted carries: the splices that put it at the new place, and the elements that leave the old one. */
export interface Carried {
  readonly splices: readonly XmlSplice[];
  readonly gone: ReadonlySet<number>;
}

const NOTHING: Carried = { splices: [], gone: new Set() };

/** The marks of `from` whose range is whole in it: a bookmark or permission of both ends, a comment with its reference. */
function whole(n: Named, from: Half): Mark[] {
  return from.marks.filter((m) => {
    const names = from.marks.flatMap((x) => (x.key === m.key ? [n.name[x.el] ?? ""] : []));
    const [start, end] = ["Start", "End"].map((edge) => names.some((x) => x.endsWith(edge)));
    return start === end && (m.key.startsWith("w:comment|") ? names.includes("w:r") : start);
  });
}

/**
 * What stands on the words of a paragraph moved whole, `from` to `to`, carried with them as the move is accepted: its
 * bookmarks, comments and permissions, each at the words it stood at, or around all of them where the new place's were
 * changed. No comment where the new place has comments of its own, as an editor that copies them writes it.
 */
export function carriedWith(n: Named, from: MoveHalf, to: MoveHalf): Carried {
  const [had, has] = [halfOf(n, from.p, from.halves), halfOf(n, to.p, to.halves)];
  if (had.others || has.words === "" || had.marks.length === 0) return NOTHING;
  const commented = has.marks.some((m) => m.key.startsWith("w:comment|"));
  const goes = whole(n, had)
    .filter((m) => !(commented && m.key.startsWith("w:comment|")))
    .map((m) => (had.words === has.words ? m : { ...m, at: (n.name[m.el] ?? "").endsWith("Start") ? 0 : has.words.length }));
  const splices = putAt(n, has, goes, (el) => source(n, el));
  return splices === null ? NOTHING : { splices, gone: new Set(goes.map((m) => m.el)) };
}

/**
 * Copies of the bookmarks whole in a paragraph a pending move took away, `from`, on the words in its new place, `to`:
 * each at the words it stands at, or around all of them where the new place's words were changed. `made`: a copy's
 * ends, by the bookmark's; "" for none.
 */
export function copiedMarks(
  n: Named,
  from: MoveHalf,
  to: MoveHalf,
  made: (el: number) => string,
): readonly XmlSplice[] {
  const [had, has] = [halfOf(n, from.p, from.halves), halfOf(n, to.p, to.halves)];
  const same = !had.others && had.words === has.words;
  const marks = whole(n, had)
    .filter((m) => m.key.startsWith("w:bookmark|"))
    .map((m) => {
      const start = n.name[m.el] === "w:bookmarkStart";
      return same ? m : { ...m, at: start ? 0 : has.words.length };
    });
  return putAt(n, has, marks, made) ?? [];
}

/** These marks at their words in the half `has`, those of one place in one splice, in their order; null for no such place. */
function putAt(
  n: Named,
  has: Half,
  marks: readonly Mark[],
  made: (el: number) => string,
): XmlSplice[] | null {
  const put = new Map<number, string>();
  for (const m of marks) {
    const at = placeOf(n, has, m.at, n.name[n.t.parent[m.el] ?? -1] === LINK);
    if (at === null) return null;
    put.set(at, `${put.get(at) ?? ""}${made(m.el)}`);
  }
  return [...put].map(([at, text]) => ({ from: at, to: at, text }));
}

/**
 * Where offset `at` of a half's words is in the source: before the run that starts there, else after the last. Off a
 * link's edge where what goes there stood outside the link (`linked`: in one).
 */
function placeOf(n: Named, half: Half, at: number, linked: boolean): number | null {
  const next = half.runs.find((r) => r.from === at && r.to > r.from);
  if (next !== undefined) return elementRange(n.t, outer(n, next.el, 0, linked)).from;
  const last = half.runs.findLast((r) => r.to === at);
  return last === undefined ? null : elementRange(n.t, outer(n, last.el, -1, linked)).to;
}

/** The deletion that holds the run, and, not `linked`, the link the run stands first (0) or last (-1) in; else the run. */
function outer(n: Named, run: number, edge: 0 | -1, linked: boolean): number {
  let el = run;
  for (let up = n.t.parent[el] ?? -1; up >= 0 && n.name[up] !== "w:p"; up = n.t.parent[up] ?? -1) {
    if (n.name[up] !== "w:del" && children(n, up).at(edge) !== el) break;
    if (n.name[up] === LINK && linked) break;
    if (n.name[up] === LINK) return up;
    el = up;
  }
  return n.name[n.t.parent[run] ?? -1] === "w:del" ? (n.t.parent[run] ?? run) : run;
}
