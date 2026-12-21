// Marks and links moved on words the agent kept: each stretch of kept characters whose marks changed alike is one
// format_runs, and whose link changed one set_link, named by its words in the text the text batch leaves, since
// format operations go in the batch after it. An operation the paired arm cannot send is not_expressible, and
// its words go back to the base's marks in the line to write.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import { FACED } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, FormatRuns, MarkSpan } from "@agentic-office/types";
import { faceChange, type FaceFields } from "./face-change.ts";
import { formatRefusal, linkRefusal, type Refusal } from "./problems.ts";
import { textOf, unitsOf, type Unit } from "./units.ts";

/** A kept character: its place in the text after the change, as the base had it and as the agent left it. */
export interface Kept {
  readonly at: number;
  /** Its place in the line to write. */
  readonly slot: number;
  readonly base: Unit;
  readonly now: Unit;
  /** A new word's character, its base the unit whose run the core copies for it: only its face can differ. */
  readonly fresh?: true;
}
export interface SpanOps {
  readonly ops: readonly DocOp[];
  readonly refused: readonly Refusal[];
  /** Characters of the line to write to put back as the base had them, by slot. */
  readonly revert: readonly { readonly slot: number; readonly to: Partial<Unit> }[];
}

interface Delta {
  readonly add: readonly Mark[];
  readonly remove: readonly Mark[];
  /** undefined: the link did not change. */
  readonly link: string | null | undefined;
  /** The face fields that changed (faces.ts); absent when none did. */
  readonly face?: FaceFields;
}

const NAMES: Readonly<Record<Mark, string>> = {
  b: "bold",
  i: "italic",
  u: "underline",
  s: "strike",
  sup: "superscript",
  sub: "subscript",
};

function deltaOf(k: Kept): Delta | null {
  // A tab carries a face and its underline; its link is that of the words around it. A field carries a face only,
  // which all its runs take (core ops/format-runs.ts).
  const atom = k.base.kind === "atom" && FACED.has(k.base.atom ?? "control");
  if (k.base.kind !== "text" && k.base.kind !== "tab" && !atom) return null;
  const face = faceChange(k.base.look, k.now.look);
  if (atom) return face === null ? null : { add: [], remove: [], link: undefined, face };
  const faced = face === null ? {} : { face };
  if (k.fresh === true)
    return face === null ? null : { add: [], remove: [], link: undefined, ...faced };
  const add = k.now.marks.filter((m) => !k.base.marks.includes(m));
  const remove = k.base.marks.filter((m) => !k.now.marks.includes(m));
  const link = k.now.link === k.base.link ? undefined : k.now.link;
  return add.length === 0 && remove.length === 0 && link === undefined && face === null
    ? null
    : { add, remove, link, ...faced };
}

const keyOf = (d: Delta | null): string => (d === null ? "" : JSON.stringify(d));

interface Span {
  readonly from: number;
  readonly to: number;
  readonly delta: Delta;
  readonly kept: readonly Kept[];
}

function spansOf(kept: readonly Kept[]): Span[] {
  const out: Span[] = [];
  let i = 0;
  while (i < kept.length) {
    const first = kept[i] as Kept;
    const d = deltaOf(first);
    let j = i + 1;
    while (
      j < kept.length &&
      (kept[j]?.at ?? 0) === (kept[j - 1]?.at ?? 0) + 1 &&
      keyOf(deltaOf(kept[j] as Kept)) === keyOf(d)
    )
      j++;
    if (d !== null)
      out.push({
        from: first.at,
        to: (kept[j - 1]?.at ?? first.at) + 1,
        delta: d,
        kept: kept.slice(i, j),
      });
    i = j;
  }
  return out;
}

/** The 1-based occurrence of the words at `from` among their matches in `text`, folded; absent when they occur once. */
function occurrence(text: string, words: string, from: number): { occurrence?: number } {
  const hay = foldMap(text).folded;
  const needle = foldMap(words).folded;
  let n = 0;
  let mine = 1;
  for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + 1)) {
    n++;
    if (at < from) mine = n + 1;
  }
  return n > 1 ? { occurrence: Math.min(mine, n) } : {};
}

/**
 * Where a format names its words, `from` its offset in the text: the span's own characters exactly where it starts or
 * ends with a space or holds only spaces, so the spaces inside a marked span get the mark with its words.
 */
function spanAt(
  anchor: AnchorId,
  text: string,
  raw: string,
  from: number,
): Pick<FormatRuns, "anchor" | "expect" | "occurrence" | "exact"> {
  const words = raw.trim();
  if (words === raw) return { anchor, expect: words, ...occurrence(text, words, from) };
  const hits: number[] = [];
  for (let at = text.indexOf(raw); at >= 0; at = text.indexOf(raw, at + 1)) hits.push(at);
  const mine = hits.indexOf(from) + 1;
  return { anchor, expect: raw, exact: true, ...(hits.length > 1 ? { occurrence: mine } : {}) };
}

/** Marks written as **, * and ~~: their delimiters never open or close on a space (marks/render.ts). */
const DELIMITED: readonly Mark[] = ["b", "i", "s"];
const isSpace = (u: Unit | undefined): boolean => u?.kind === "text" && /^\s$/u.test(u.ch);

/** The place of the nearest character on one side of `at` that is text and no space; -1 at the line's edge. */
function beside(after: readonly Unit[], at: number, step: 1 | -1): number {
  for (let i = at + step; i >= 0 && i < after.length; i += step) {
    const u = after[i];
    if (u?.kind === "text" && !isSpace(u)) return i;
  }
  return -1;
}

/**
 * A kept space as its line writes it. A line gives a space bold, italic or strike only between words that both have
 * it, since the delimiters cannot open or close on the space. Where neither word beside it has one and a word beside
 * it lost it, the space loses it with them, as a cell or line whose ** the agent took off; where a word beside it
 * lacks one otherwise, the line cannot say, and the space keeps the base's.
 */
function asWritten(after: readonly Unit[], byAt: ReadonlyMap<number, Kept>, k: Kept): Kept {
  if (k.fresh === true || !isSpace(k.base)) return k;
  const sides = [beside(after, k.at, -1), beside(after, k.at, 1)];
  const now = (i: number): readonly Mark[] => (i < 0 ? [] : (after[i]?.marks ?? []));
  const was = (i: number): readonly Mark[] => byAt.get(i)?.base.marks ?? now(i);
  const has = (m: Mark): boolean => {
    if (!DELIMITED.includes(m)) return k.now.marks.includes(m);
    const held = sides.map((i) => now(i).includes(m));
    if (held.every((h) => h)) return k.now.marks.includes(m);
    const lost = sides.some((i, n) => held[n] === false && was(i).includes(m));
    return held.every((h) => !h) && lost ? false : k.base.marks.includes(m);
  };
  const marks = [...new Set([...k.base.marks, ...k.now.marks])].filter(has);
  return { ...k, now: { ...k.now, marks } };
}

function runFields(d: Delta): Partial<FormatRuns> {
  const out: Record<string, unknown> = {};
  for (const [m, field] of [
    ["b", "bold"],
    ["i", "italic"],
    ["u", "underline"],
    ["s", "strike"],
  ] as const) {
    if (d.add.includes(m)) out[field] = true;
    if (d.remove.includes(m)) out[field] = false;
  }
  if (d.add.includes("sup")) out["script"] = "superscript";
  else if (d.add.includes("sub")) out["script"] = "subscript";
  else if (d.remove.includes("sup") || d.remove.includes("sub")) out["script"] = "baseline";
  return { ...out, ...d.face };
}

function markWords(d: Delta): string {
  const made = d.add.map((m) => NAMES[m]);
  const lost = d.remove.map((m) => NAMES[m]);
  const parts = [
    made.length === 0 ? null : `was made ${made.join(" and ")}`,
    lost.length === 0 ? null : `lost its ${lost.join(" and ")}`,
  ].filter((p) => p !== null);
  return parts.join(" and ");
}

function linkWords(words: string, d: Delta, base: string | null): string {
  if (base === null) return `"${words}" was given a link.`;
  return d.link === null
    ? `The link on "${words}" is gone.`
    : `The link on "${words}" was changed.`;
}

function target(link: string | null): Extract<DocOp, { op: "set_link" }>["target"] {
  if (link === null) return null;
  return link.startsWith("#") ? { bookmark: link.slice(1) } : { url: link };
}

export function spanOps(
  anchor: AnchorId,
  after: readonly Unit[],
  kept: readonly Kept[],
  expressible: ReadonlySet<DocOp["op"]>,
): SpanOps {
  const text = textOf(after);
  const ops: DocOp[] = [];
  const refused: Refusal[] = [];
  const revert: { slot: number; to: Partial<Unit> }[] = [];
  const byAt = new Map(kept.map((k) => [k.at, k] as const));
  for (const s of spansOf(kept.map((k) => asWritten(after, byAt, k)))) {
    const raw = textOf(after.slice(s.from, s.to));
    const at = spanAt(anchor, text, raw, textOf(after.slice(0, s.from)).length);
    const words = at.expect ?? raw;
    const back = (to: (u: Unit) => Partial<Unit>): void => {
      for (const k of s.kept) revert.push({ slot: k.slot, to: to(k.base) });
    };
    if (s.delta.add.length + s.delta.remove.length > 0 || s.delta.face !== undefined) {
      if (expressible.has("format_runs"))
        ops.push({ op: "format_runs", ...at, ...runFields(s.delta) });
      else {
        refused.push(formatRefusal(`"${words}" ${markWords(s.delta) || "changed its look"}.`));
        back((u) => ({ marks: u.marks, ...(u.look === undefined ? {} : { look: u.look }) }));
      }
    }
    if (s.delta.link !== undefined) {
      const was = s.kept[0]?.base.link ?? null;
      if (expressible.has("set_link"))
        ops.push({
          op: "set_link",
          anchor: at.anchor,
          expect: words,
          ...(at.occurrence === undefined ? {} : { occurrence: at.occurrence }),
          ...(at.exact === true ? { exact: true } : {}),
          target: target(s.delta.link),
        });
      else {
        refused.push(linkRefusal(linkWords(words, s.delta, was)));
        back((u) => ({ link: u.link }));
      }
    }
  }
  return { ops, refused, revert };
}

/** A unit that carries marks: a text, or a tab its underline. */
const marked = (u: Unit): boolean => u.kind === "text" || u.kind === "tab";
const marksKey = (u: Unit): string => (marked(u) ? [...u.marks].sort().join(",") : "");

/** A text's runs of characters and tabs with marks, as [from, to, marks] by offset in its match text. */
function markedRuns(
  units: readonly Unit[],
): { from: number; to: number; marks: readonly Mark[] }[] {
  const out: { from: number; to: number; marks: readonly Mark[] }[] = [];
  let at = 0;
  units.forEach((u, i) => {
    const last = out.at(-1);
    if (marked(u) && u.marks.length > 0) {
      if (last !== undefined && last.to === at && marksKey(units[i - 1] as Unit) === marksKey(u))
        last.to += u.ch.length;
      else out.push({ from: at, to: at + u.ch.length, marks: u.marks });
    }
    at += u.ch.length;
  });
  return out;
}

/** The spans of a new line's text that carry marks (NewBlock.marks), by offset in its match text. */
export function markSpans(tokens: readonly InlineToken[]): MarkSpan[] {
  return markedRuns(unitsOf(tokens)).map((r) => ({ from: r.from, to: r.to, marks: [...r.marks] }));
}
