// A thread whose range holds only deleted words is one Word does not draw, even with its reference mark inside the
// deletion. Word draws the thread and its reply once the range takes in kept words. So a reply to such a thread
// starts the thread's range at the kept words before it, where Word shows it; with none before it in the paragraph,
// it ends the range at the kept words after it.
// Word's own files, written with changes tracked: (a) a comment on words then all deleted has its range start before
// the w:del, its range end and reference inside it; Word draws no balloon, and Accept removes it. (b) A comment on a
// kept word and the words after it, the later ones then deleted, has its start before the kept word, its end and
// reference inside the w:del; Word draws it, and Accept removes it, kept word and all. (c) Words deleted, then
// commented: the range is around the w:del, the reference after it, outside; no balloon, and Accept removes it. A
// comment whose range takes in a kept word and whose reference is outside the deletion Word draws, and Accept keeps.
// A comment ao puts on struck words ends its range and has its reference directly after the deletion (end-after.ts),
// which Word and LibreOffice draw and Accept keeps on the kept word; it and (b) read alike here, but for `stays`.
import { attr, child, children, type Named, type WDoc } from "../wml/index.ts";
import { decodeText } from "../xml/index.ts";

/**
 * Where a thread's range moves to show in Word: the kept run its start markers go before, or with no kept run before
 * it, the kept run its end markers go after (`ends`).
 */
export interface KeptStart {
  readonly run: number;
  /** The markers to move: the thread's starts, or with `ends`, its ends. */
  readonly starts: readonly number[];
  /** The kept run's words, which the result names. */
  readonly words: string;
  readonly ends?: true;
}

const inDeletion = (n: Named, i: number): boolean => {
  for (let p = n.t.parent[i] ?? -1; p >= 0; p = n.t.parent[p] ?? -1) {
    if (n.name[p] === "w:del") return true;
    if (n.name[p] === "w:p") return false;
  }
  return false;
};

const paragraphOf = (n: Named, i: number): number => {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
};

/** The text of the w:t or w:delText element `i`. */
const textOf = (n: Named, i: number): string =>
  decodeText(n.t.source.slice(n.t.start[i + 1] ?? 0, n.t.start[n.t.pair[i] ?? i] ?? 0));

/** The text of the w:t elements in run `run`. */
function runWords(n: Named, run: number): string {
  let out = "";
  for (let i = run + 1; i < (n.t.pair[run] ?? run); i++)
    if (n.name[i] === "w:t") out += textOf(n, i);
  return out;
}

/** The first kept run of paragraph `p` between elements `from` and `to`, walking `step` (1 or -1); -1 for none. */
function keptRun(n: Named, from: number, to: number, step: 1 | -1): number {
  for (let i = from; i !== to; i += step) {
    if (n.name[i] !== "w:t" || inDeletion(n, i)) continue;
    const run = n.t.parent[i] ?? -1;
    if (n.name[run] === "w:r") return run;
  }
  return -1;
}

/**
 * The kept run before the range of the thread `ids` in story `n` when that range holds deleted words and no kept ones,
 * else the kept run after it; null when it holds kept words, holds no deleted ones, or its paragraph keeps none.
 */
export function keptStart(n: Named, ids: readonly string[]): KeptStart | null {
  const marks = (name: string): number[] => {
    const out: number[] = [];
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === name && ids.includes(attr(n, i, "w", "id") ?? "")) out.push(i);
    return out;
  };
  const starts = marks("w:commentRangeStart");
  const end = Math.max(-1, ...marks("w:commentRangeEnd"));
  const first = Math.min(...starts);
  if (starts.length === 0 || end < first) return null;
  let deleted = false;
  for (let i = first + 1; i < end; i++) {
    if (n.name[i] === "w:t" && !inDeletion(n, i)) return null;
    if (n.name[i] === "w:delText") deleted = true;
  }
  if (!deleted) return null;
  const p = paragraphOf(n, first);
  const before = keptRun(n, first - 1, p, -1);
  if (before >= 0) return { run: before, starts, words: runWords(n, before) };
  const after = keptRun(n, end + 1, n.t.pair[p] ?? end, 1);
  if (after < 0) return null;
  return { run: after, starts: marks("w:commentRangeEnd"), words: runWords(n, after), ends: true };
}

/**
 * A comment whose range holds deleted words and no inserted ones, read from the file alone. `quote`: its deleted
 * words, first to last. `kept`: the kept words its range takes in on one side of them, so that Word draws it (form b,
 * and what struck.ts writes): one word, or the words of the paragraphs beside theirs; null when the range holds
 * deleted words only, which Word does not draw (forms a and c).
 */
export interface StruckRange {
  readonly quote: string;
  readonly kept: string | null;
  /** Its reference is in no deletion: Accept leaves it on the kept words. */
  readonly stays: boolean;
  /** Words of it are a move's source: Accept takes the comment to where the words went (threads.ts movable). */
  readonly moved: boolean;
}

type Kind = "kept" | "gone" | "moved" | "added";
interface Seg {
  readonly kind: Kind;
  readonly text: string;
}

/** Whether a text element is kept, deleted or inserted, by its nearest change around it in its paragraph. */
function kindOf(n: Named, i: number): Kind {
  for (let p = n.t.parent[i] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1) {
    const name = n.name[p];
    if (name === "w:del") return "gone";
    if (name === "w:moveFrom") return "moved";
    if (name === "w:ins" || name === "w:moveTo") return "added";
  }
  return "kept";
}

const worded = (s: Seg): boolean => /\S/u.test(s.text);
const isStruck = (s: Seg): boolean => s.kind === "gone" || s.kind === "moved";
const joined = (segs: readonly Seg[]): string => segs.map((s) => s.text).join("");
/** Words on one line: a paragraph's break between them read as a space. */
const flat = (text: string): string => text.trim().replace(/\s+/gu, " ");

/**
 * The kept words on one side of a range's deleted words, as its mark names them: one word, or the words of the
 * paragraphs beside theirs, which a paragraph's break parts from them (`apart`, the text between); null for any other.
 */
function keptSide(text: string, apart: string): string | null {
  const words = flat(text);
  return words !== "" && (!words.includes(" ") || apart.includes("\n")) ? words : null;
}

/** A range's segments as a StruckRange but for `stays`; null for a range of any other kind. */
function struckOf(segs: readonly Seg[]): Omit<StruckRange, "stays"> | null {
  const gone = segs.flatMap((s, k) => (isStruck(s) && worded(s) ? [k] : []));
  const first = gone[0];
  const last = gone.at(-1);
  if (first === undefined || last === undefined) return null;
  if (segs.some((s) => s.kind === "added" && worded(s))) return null;
  const mid = segs.slice(first, last + 1);
  if (mid.some((s) => s.kind === "kept" && worded(s))) return null;
  const quote = flat(joined(mid));
  const moved = mid.some((s) => s.kind === "moved" && worded(s));
  const lead = joined(segs.slice(0, first));
  const tail = joined(segs.slice(last + 1));
  if (lead.trim() === "" && tail.trim() === "") return { quote, kept: null, moved };
  if (lead.trim() !== "" && tail.trim() !== "") return null;
  const kept =
    lead.trim() === ""
      ? keptSide(tail, tail.slice(0, tail.search(/\S/u)))
      : keptSide(lead, lead.slice(lead.trimEnd().length));
  return kept === null ? null : { quote, kept, moved };
}

const segments = new WeakMap<WDoc, ReadonlyMap<string, readonly Seg[]>>();

/** What each comment's range holds, by its w:id: its texts in document order, kept, deleted or inserted. */
function rangeSegs(wdoc: WDoc): ReadonlyMap<string, readonly Seg[]> {
  const known = segments.get(wdoc);
  if (known !== undefined) return known;
  const out = new Map<string, readonly Seg[]>();
  for (const { named: n } of wdoc.stories) {
    const open = new Map<string, Seg[]>();
    for (let i = 0; i < n.t.count; i++) {
      const name = n.name[i];
      if (name === "w:commentRangeStart" || name === "w:commentRangeEnd") {
        const id = attr(n, i, "w", "id") ?? "";
        const segs = open.get(id);
        if (name === "w:commentRangeStart" && segs === undefined) open.set(id, []);
        if (name === "w:commentRangeEnd" && segs !== undefined) {
          open.delete(id);
          out.set(id, segs);
        }
        continue;
      }
      if (open.size === 0) continue;
      // A paragraph's start parts the words of a range that runs on into it.
      const seg: Seg | null =
        name === "w:p"
          ? { kind: "kept", text: "\n" }
          : name === "w:t" || name === "w:delText"
            ? { kind: kindOf(n, i), text: textOf(n, i) }
            : name === "w:tab" || name === "w:br"
              ? { kind: kindOf(n, i), text: " " }
              : null;
      if (seg !== null) for (const segs of open.values()) segs.push(seg);
    }
  }
  segments.set(wdoc, out);
  return out;
}

/** The living words each comment is on where its range runs on over paragraphs, by its w:id, a line for each of them. */
export const wordsOverLines = (wdoc: WDoc): ReadonlyMap<string, string> =>
  new Map(
    [...rangeSegs(wdoc)].flatMap(([id, segs]) => {
      const words = joined(segs.filter((s) => !isStruck(s))).replace(/^\n+|\n+$/gu, "");
      return words.includes("\n") ? [[id, words] as const] : [];
    }),
  );

const ranges = new WeakMap<WDoc, ReadonlyMap<string, StruckRange>>();

/** Each comment of the file whose range holds deleted words and no inserted ones, by its w:id (StruckRange). */
export function struckRanges(wdoc: WDoc): ReadonlyMap<string, StruckRange> {
  const known = ranges.get(wdoc);
  if (known !== undefined) return known;
  const stay = staysOnAccept(wdoc);
  const out = new Map<string, StruckRange>();
  for (const [id, segs] of rangeSegs(wdoc)) {
    const s = struckOf(segs);
    if (s !== null) out.set(id, { ...s, stays: stay.has(id) });
  }
  ranges.set(wdoc, out);
  return out;
}

/** The comments, by w:id, whose range holds deleted words and living ones: a write may have widened it (widen.ts). */
export function rangesPastStruck(wdoc: WDoc): string[] {
  const holds = (segs: readonly Seg[], gone: boolean): boolean => segs.some((s) => worded(s) && isStruck(s) === gone);
  return [...rangeSegs(wdoc)].flatMap(([id, segs]) => (holds(segs, true) && holds(segs, false) ? [id] : []));
}

const GONE = new Set(["w:del", "w:moveFrom"]);

/**
 * Whether a pending change of `kinds` takes element `i` with it once decided: such an element around it, or a table
 * row whose properties mark the row so.
 */
export function takenBy(n: Named, i: number, kinds: ReadonlySet<string>): boolean {
  for (let p = n.t.parent[i] ?? -1; p >= 0; p = n.t.parent[p] ?? -1) {
    if (kinds.has(n.name[p] ?? "")) return true;
    const props = n.name[p] === "w:tr" ? child(n, p, "w:trPr") : -1;
    if (props >= 0 && children(n, props).some((c) => kinds.has(n.name[c] ?? ""))) return true;
  }
  return false;
}

/**
 * The comments, by w:id, whose reference Accept leaves in place: no deletion, move away or deleted row holds it, so
 * accepting the deletions beside the comment leaves it on its kept words.
 */
export function staysOnAccept(wdoc: WDoc): Set<string> {
  const out = new Set<string>();
  for (const { named: n } of wdoc.stories)
    for (let i = 0; i < n.t.count; i++)
      if (n.name[i] === "w:commentReference" && !takenBy(n, i, GONE))
        out.add(attr(n, i, "w", "id") ?? "");
  return out;
}
