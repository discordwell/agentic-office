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
import { attr, child, children, placesOf, placesWithin, type Named, type WDoc } from "../wml/index.ts";
import { decodeText } from "../xml/index.ts";

/** The text of the w:t or w:delText element `i`. */
const textOf = (n: Named, i: number): string =>
  decodeText(n.t.source.slice(n.t.start[i + 1] ?? 0, n.t.start[n.t.pair[i] ?? i] ?? 0));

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
  /** The w:id of the move away its first words are in: Accept takes the comment to where they went (threads.ts movable). */
  readonly moved: string | null;
}

type Kind = "kept" | "gone" | "moved" | "added";
interface Seg {
  readonly kind: Kind;
  readonly text: string;
  /** The paragraph it stands in, by its token. */
  readonly para: number;
  /** The w:id of the change its kind comes from; "" for a kept one. */
  readonly by: string;
}

/** Whether a text element is kept, deleted or inserted, by its nearest change around it in its paragraph. */
function kindOf(n: Named, i: number): Pick<Seg, "kind" | "by"> {
  for (let p = n.t.parent[i] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1) {
    const name = n.name[p];
    const kind = name === "w:del" ? "gone" : name === "w:moveFrom" ? "moved" : name === "w:ins" || name === "w:moveTo" ? "added" : null;
    if (kind !== null) return { kind, by: attr(n, p, "w", "id") ?? "" };
  }
  return { kind: "kept", by: "" };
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
  const moved = mid.find((s) => s.kind === "moved" && worded(s))?.by ?? null;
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
    let para = -1;
    for (let i = 0; i < n.t.count; i++) {
      if (open.size === 0) {
        // Nothing is read between the ranges.
        const next = placesWithin(n, "w:commentRangeStart", i, n.t.count)[0];
        if (next === undefined) break;
        para = placesWithin(n, "w:p", 0, next).at(-1) ?? -1;
        i = next;
      }
      const name = n.name[i];
      if (name === "w:p") para = i;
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
      // A paragraph's start parts the words of a range that runs on into it.
      const seg: Seg | null =
        name === "w:p"
          ? { kind: "kept", by: "", text: "\n", para }
          : name === "w:t" || name === "w:delText"
            ? { ...kindOf(n, i), text: textOf(n, i), para }
            : name === "w:tab" || name === "w:br"
              ? { ...kindOf(n, i), text: " ", para }
              : null;
      if (seg !== null) for (const segs of open.values()) segs.push(seg);
    }
  }
  segments.set(wdoc, out);
  return out;
}

/** The living words in a comment's range, a line for each paragraph of them, and the one they begin in, by its token. */
export interface UnderComment {
  readonly words: string;
  readonly para: number;
  /** They begin in a paragraph before the first struck word, where no write of ao's lets a range reach (widen.ts). */
  readonly ahead: boolean;
}
/** What each comment with living words in its range stands on, by its w:id. */
export const underComments = (wdoc: WDoc): ReadonlyMap<string, UnderComment> =>
  new Map(
    [...rangeSegs(wdoc)].flatMap(([id, segs]) => {
      const living = segs.filter((s) => !isStruck(s));
      const first = living.find(worded);
      if (first === undefined) return [];
      const gone = segs.find((s) => isStruck(s) && worded(s));
      const ahead = gone !== undefined && first.para < gone.para;
      return [[id, { words: joined(living).replace(/^\n+|\n+$/gu, ""), para: first.para, ahead }] as const];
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
    for (const i of placesOf(n, "w:commentReference")) if (!takenBy(n, i, GONE)) out.add(attr(n, i, "w", "id") ?? "");
  return out;
}
