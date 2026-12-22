// Marks moved on words the agent kept: each stretch of kept characters whose marks changed alike is one format_runs,
// named by its words in the text the text batch leaves, since format operations go in the batch after it. Words made a
// link take a link's look and words that lose theirs lose it (FormatRuns.link); the link itself is links.ts'. An
// operation the paired arm cannot send is not_expressible, and its words go back to the base's marks in the line to
// write.
import type { InlineToken, Mark } from "@agentic-office/contracts";
import { FACED } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, FormatRuns, MarkSpan } from "@agentic-office/types";
import { besideFonts, changeAt, changeOf, faceChange, touches, type FaceFields } from "./face-change.ts";
import { asLinked } from "./links.ts";
import { formatRefusal, linkRefusal, type Refusal } from "./problems.ts";
import { spanAt } from "./span-at.ts";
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
  /** undefined: the link did not change, or a save writes it (links.ts). */
  readonly link: string | null | undefined;
  /** A link's look given or taken off; absent where neither. */
  readonly look?: boolean;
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

function deltaOf(kept: Kept, linked: boolean): Delta | null {
  const k = linked ? { ...kept, now: asLinked(kept.now, kept.base) } : kept;
  // A tab carries a face and its underline; its link is that of the words around it. A field carries a face only,
  // which all its runs take (core ops/format-runs.ts).
  const atom = k.base.kind === "atom" && FACED.has(k.base.atom ?? "control");
  if (k.base.kind !== "text" && k.base.kind !== "tab" && !atom) return null;
  const face = atom ? faceChange(k.base.look, k.now.look) : changeAt(k.base.ch, k.base.look, k.now.look);
  if (atom) return face === null ? null : { add: [], remove: [], link: undefined, face };
  const [was, now] = [k.base.link, k.now.link];
  const look = linked && (was === null) !== (now === null) ? { look: now !== null } : {};
  const faced = { ...look, ...(face === null ? {} : { face }) };
  if (k.fresh === true)
    return Object.keys(faced).length === 0
      ? null
      : { add: [], remove: [], link: undefined, ...faced };
  const add = k.now.marks.filter((m) => !k.base.marks.includes(m));
  const remove = k.base.marks.filter((m) => !k.now.marks.includes(m));
  const link = linked || now === was ? undefined : now;
  return add.length + remove.length + Object.keys(faced).length === 0 && link === undefined
    ? null
    : { add, remove, link, ...faced };
}

const keyOf = (d: Delta | null): string => (d === null ? "" : JSON.stringify(d));

/** The key of a change without the typefaces it asks: "" where it asks nothing else. */
function keyBeside(d: Delta | null): string {
  if (d?.face === undefined) return keyOf(d);
  const { face, ...rest } = d;
  const beside = besideFonts(face);
  const asks = d.add.length + d.remove.length > 0 || d.link !== undefined || d.look !== undefined;
  return beside === null ? (asks ? keyOf(rest) : "") : keyOf({ ...rest, face: beside });
}

/**
 * The change of a stretch that takes in the character after it too, or null where that starts another: one change on
 * both, or typefaces the one asks for its script's letters where the other is a letter of another, as a figure amid
 * Chinese words.
 */
function joined(of: readonly Kept[], d: Delta, next: Kept, e: Delta | null): Delta | null {
  if (keyOf(d) === keyOf(e)) return d;
  if (keyBeside(d) !== keyBeside(e) || next.base.kind === "atom") return null;
  const free = (face: FaceFields | undefined, k: Kept): boolean =>
    k.base.kind !== "atom" && !touches(face ?? {}, k.base.ch);
  if (free(d.face, next) && keyOf(e) === keyBeside(e)) return d;
  return e !== null && keyOf(d) === keyBeside(d) && of.every((k) => free(e.face, k)) ? e : null;
}

interface Span {
  readonly from: number;
  readonly to: number;
  readonly delta: Delta;
  readonly kept: readonly Kept[];
}

function spansOf(kept: readonly Kept[], linked: boolean): Span[] {
  const out: Span[] = [];
  let i = 0;
  while (i < kept.length) {
    const first = kept[i] as Kept;
    let d = deltaOf(first, linked);
    let [j, end] = [i + 1, i + 1];
    for (; d !== null && j < kept.length; j++) {
      const next = kept[j] as Kept;
      if (next.at !== (kept[j - 1]?.at ?? 0) + 1) break;
      const e = deltaOf(next, linked);
      const both = joined(kept.slice(i, j), d, next, e);
      if (both === null) break;
      d = both;
      if (e !== null) end = j + 1;
    }
    if (d !== null)
      out.push({
        from: first.at,
        to: (kept[end - 1]?.at ?? first.at) + 1,
        delta: d,
        kept: kept.slice(i, end),
      });
    i = end;
  }
  return out;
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

function runFields(d: Delta, words: string): Partial<FormatRuns> {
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
  return { ...out, ...(d.face === undefined ? {} : changeOf(d.face, words)), ...(d.look === undefined ? {} : { link: d.look }) };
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
  const linked = expressible.has("set_link") && expressible.has("format_runs");
  for (const s of spansOf(
    kept.map((k) => asWritten(after, byAt, k)),
    linked,
  )) {
    const raw = textOf(after.slice(s.from, s.to));
    const at = spanAt(anchor, text, raw, textOf(after.slice(0, s.from)).length);
    const words = at.expect;
    const back = (to: (u: Unit) => Partial<Unit>): void => {
      for (const k of s.kept) revert.push({ slot: k.slot, to: to(k.base) });
    };
    const { add, remove, face, look, link } = s.delta;
    if (add.length + remove.length > 0 || face !== undefined || look !== undefined) {
      if (expressible.has("format_runs"))
        ops.push({ op: "format_runs", ...at, ...runFields(s.delta, raw) });
      else {
        refused.push(formatRefusal(`"${words}" ${markWords(s.delta) || "changed its look"}.`));
        back((u) => ({ marks: u.marks, ...(u.look === undefined ? {} : { look: u.look }) }));
      }
    }
    if (link !== undefined) {
      refused.push(linkRefusal(linkWords(words, s.delta, s.kept[0]?.base.link ?? null)));
      back((u) => ({ link: u.link }));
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

/**
 * The spans of a new line's text that carry marks (NewBlock.marks), by offset in its match text; a link's underline is
 * its look, which goes on with it.
 */
export function markSpans(tokens: readonly InlineToken[]): MarkSpan[] {
  return markedRuns(unitsOf(tokens).map((u) => asLinked(u, null))).map((r) => ({
    from: r.from,
    to: r.to,
    marks: [...r.marks],
  }));
}
