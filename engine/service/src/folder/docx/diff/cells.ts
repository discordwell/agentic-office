// One cell's paragraphs against its base. A paragraph the agent's line names by its {anchor} pairs with that paragraph;
// the rest pair by their words, then by likeness, else by place, so a paragraph taken out of the middle is deleted and
// an edited one stays paired with its own base, whose marks its kept words keep. A cell keeps one paragraph, so its
// last paragraph taken out is emptied by the core and keeps its mark, as Word keeps a cell's end, and a delete of it
// under tracking is refused; direct, with a paragraph before it that stays, it goes whole.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { readFace, tokensMatchText, type FaceOf } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, MarkSpan, SetParagraph } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { CellPart, Collect } from "./collect.ts";
import { printFace, shownFaces } from "./faces.ts";
import { cellLookFields } from "./own-look.ts";
import { styleSpacing } from "./styles.ts";
import type { PartHead } from "./line.ts";
import type { Refusal } from "./problems.ts";
import { diffText, withTrail } from "./text.ts";

type Part = readonly InlineToken[];
/** A new paragraph's text with its marks and the field tokens it copies (NewBlock.fields), as rows.ts makes it. */
export type NewCell = {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
  readonly fields?: readonly string[];
};

/** Base paragraph b and agent paragraph n paired; null on one side: deleted, or new. */
interface Pair {
  readonly b: number | null;
  readonly n: number | null;
}

/** A part's words, for likeness: letters and digits. */
const wordsOf = (t: string): string[] => t.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

/** How alike two parts read, 0 to 1: the words they share over the words of the longer; two empty parts are alike. */
function likeness(a: string, b: string): number {
  const x = wordsOf(a);
  const left = wordsOf(b);
  if (x.length === 0 && left.length === 0) return a.trim() === b.trim() ? 1 : 0;
  const longer = Math.max(x.length, left.length);
  let same = 0;
  for (const w of x) {
    const k = left.indexOf(w);
    if (k < 0) continue;
    same++;
    left.splice(k, 1);
  }
  return same / longer;
}

/**
 * One gap between equal parts: each new part with the likeliest base part after the last one paired, else by place.
 * A part that is no paragraph (a nested table) pairs only with its own line, so it is never edited as text.
 */
function pairGap(
  was: readonly string[],
  now: readonly string[],
  gap: { readonly b: readonly number[]; readonly n: readonly number[] },
  text: (b: number) => boolean,
): Pair[] {
  const out: Pair[] = [];
  const gapB = gap.b;
  let from = 0;
  for (const n of gap.n) {
    let best = -1;
    let score = 0;
    for (let k = from; k < gapB.length; k++) {
      const s = text(gapB[k] ?? -1) ? likeness(was[gapB[k] ?? -1] ?? "", now[n] ?? "") : 0;
      if (s > score) [best, score] = [k, s];
    }
    if (best < 0) best = gapB.findIndex((b, k) => k >= from && text(b));
    if (best < 0) {
      out.push({ b: null, n });
      continue;
    }
    for (let k = from; k < best; k++) out.push({ b: gapB[k] ?? null, n: null });
    out.push({ b: gapB[best] ?? null, n });
    from = best + 1;
  }
  for (let k = from; k < gapB.length; k++) out.push({ b: gapB[k] ?? null, n: null });
  return out;
}

/** The pairs in order: the longest common run of equal parts, and within each gap between them, by likeness. */
export function pairParts(
  was: readonly string[],
  now: readonly string[],
  text: (b: number) => boolean = () => true,
): Pair[] {
  const rows = was.length + 1;
  const cols = now.length + 1;
  const lcs = Array.from({ length: rows * cols }, () => 0);
  const at = (i: number, j: number): number => lcs[i * cols + j] ?? 0;
  for (let i = was.length - 1; i >= 0; i--)
    for (let j = now.length - 1; j >= 0; j--)
      lcs[i * cols + j] =
        was[i] === now[j] ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out: Pair[] = [];
  let gapB: number[] = [];
  let gapN: number[] = [];
  const flush = (): void => {
    out.push(...pairGap(was, now, { b: gapB, n: gapN }, text));
    gapB = [];
    gapN = [];
  };
  let i = 0;
  let j = 0;
  while (i < was.length && j < now.length) {
    if (was[i] === now[j]) {
      flush();
      out.push({ b: i++, n: j++ });
    } else if (at(i + 1, j) >= at(i, j + 1)) gapB.push(i++);
    else gapN.push(j++);
  }
  while (i < was.length) gapB.push(i++);
  while (j < now.length) gapN.push(j++);
  flush();
  return out;
}

/**
 * The pairs, the paragraphs the agent's parts name by anchor first, in order, then by words in each gap between
 * them. Anchors out of order or named twice are read as none.
 */
function pairAnchored(
  ids: readonly AnchorId[],
  named: readonly (AnchorId | null)[],
  was: readonly string[],
  now: readonly string[],
  text: (b: number) => boolean,
): Pair[] {
  const hits = named.flatMap((id, n) => {
    const b = id === null ? -1 : ids.indexOf(id);
    return b < 0 ? [] : [[b, n] as const];
  });
  const ordered = hits.every(([b], k) => k === 0 || b > (hits[k - 1]?.[0] ?? -1));
  if (hits.length === 0 || !ordered) return pairParts(was, now, text);
  const out: Pair[] = [];
  let [b0, n0] = [0, 0];
  for (const [b, n] of [...hits, [ids.length, now.length] as const]) {
    const gap = pairParts(was.slice(b0, b), now.slice(n0, n), (x) => text(x + b0));
    for (const p of gap)
      out.push({ b: p.b === null ? null : p.b + b0, n: p.n === null ? null : p.n + n0 });
    if (b < ids.length) out.push({ b, n });
    [b0, n0] = [b + 1, n + 1];
  }
  return out;
}

/** Each cell's paragraphs of a row line as diffCell placed them (Collect.cellParts). */
export type Parts = readonly (readonly (CellPart | null)[])[];

/**
 * Where a comment on `expect` under a row goes: the agent's cell paragraph that holds the words, as diffCell placed it,
 * since a rebuilt cell's base paragraph may be one the same save deletes; else, for a row the save leaves as it was,
 * the paragraph its {anchor} names or the one at its place; null for none.
 */
export function commentCell(
  cells: readonly (readonly AnchorId[])[],
  now: FolderLine | undefined,
  expect: string,
  parts: Parts | undefined,
): CellPart | null {
  if (now?.kind !== "row") return null;
  const k = now.cells.findIndex((c) => c.some((x) => tokensMatchText(x).includes(expect)));
  const paras = now.cells[k] ?? [];
  const p = paras.findIndex((x) => tokensMatchText(x).includes(expect));
  const placed = parts?.[k]?.[p];
  if (placed !== undefined && placed !== null) return placed;
  const anchors = cells[k] ?? [];
  const named = now.ids?.[k]?.[p] ?? null;
  const at =
    named !== null && anchors.includes(named)
      ? named
      : p === 0 || anchors.length === paras.length
        ? anchors[p]
        : undefined;
  return at === undefined ? null : { anchor: at };
}

/** A cell paragraph's own indent, tab and alignment words, as its base line and the agent's line give them. */
export interface CellLooks {
  readonly base: readonly (readonly string[])[];
  readonly now: readonly (readonly string[])[];
}

export interface CellPlace {
  readonly view: BaseView;
  readonly ids: readonly AnchorId[];
  readonly base: readonly Part[];
  readonly now: readonly Part[];
  /** Each of the agent's parts' {anchor}, null where it gives none. */
  readonly nowIds: readonly (AnchorId | null)[];
  readonly looks: CellLooks;
  readonly at: LineAt;
  /** The line the row was on in the base, where a deleted paragraph was. */
  readonly was: LineAt;
  readonly ctx: BlockContext;
}

/**
 * What one cell's paragraphs write: text edits, deletions and new paragraphs; the place as it can be written; and
 * where each of the agent's paragraphs went, which a comment on its words follows.
 */
export function diffCell(
  p: CellPlace,
  out: Collect,
  refused: Refusal[],
  newPart: (part: Part) => NewCell | { readonly refused: Refusal; readonly instead: Part },
): { readonly parts: Part[]; readonly heads: PartHead[]; readonly placed: (CellPart | null)[] } {
  const key = out.key(p.at);
  const parts: Part[] = [];
  const heads: PartHead[] = [];
  const placed: (CellPart | null)[] = p.now.map(() => null);
  const gone: number[] = [];
  let paired = -1;
  const text = (b: number): boolean => {
    const x = p.view.base.blocks.get(p.ids[b] as AnchorId)?.block;
    return x !== undefined && "text" in x;
  };
  const was = p.base.map(tokensMatchText);
  for (const { b, n } of pairAnchored(p.ids, p.nowIds, was, p.now.map(tokensMatchText), text)) {
    if (n !== null)
      heads.push({ id: b === null ? null : (p.ids[b] ?? null), look: p.looks.now[n] ?? [] });
    if (b !== null && n !== null) {
      paired = b;
      placed[n] = { anchor: p.ids[b] as AnchorId };
      parts.push(editPart(p, b, n, key, out, refused));
      lookPart(p, b, n, key, out);
    } else if (b !== null) gone.push(b);
    else if (n !== null) {
      const made = newPart(p.now[n] ?? []);
      parts.push("refused" in made ? made.instead : (p.now[n] ?? []));
      if ("refused" in made) refused.push(made.refused);
      else placed[n] = { formats: addPart(p, paired, made, key, out, p.looks.now[n] ?? []) };
    }
  }
  const anchors = gone.map((b) => p.ids[b] as AnchorId);
  if (anchors.length > 0) out.change(key, { c: "deleted", anchors, was: anchors.map(() => p.was) });
  return { parts, heads, placed };
}

function editPart(
  p: CellPlace,
  b: number,
  n: number,
  key: number,
  out: Collect,
  refused: Refusal[],
): Part {
  const id = p.ids[b] as AnchorId;
  // A cell's words show their faces against their table's own face (render/faces.ts).
  const faces = p.view.base.faces?.get(id) ?? { own: {}, style: {} };
  const d = diffText({
    anchor: id,
    at: p.at,
    base: shownFaces(p.base[b] ?? [], faces.own, faces.style),
    now: shownFaces(p.now[n] ?? [], faces.own, faces.style),
    expressible: p.ctx.expressible,
    elsewhere: p.ctx.elsewhere,
    copies: p.ctx.copies,
    controls: p.ctx.controls(id),
    equations: p.ctx.equations(id),
    typedMarks: p.ctx.typedMarks,
  });
  refused.push(...d.refused);
  const block = p.view.base.blocks.get(id)?.block;
  if (d.text !== null && block !== undefined && "text" in block)
    out.change(key, {
      c: "text",
      anchor: id,
      at: p.at,
      before: block.text,
      after: withTrail(block.text, d.text.after, tokensMatchText(p.base[b] ?? [])),
      exact: d.text.exact,
      ...(d.marks.length === 0 ? {} : { marks: d.marks }),
      ...(d.fields.length === 0 ? {} : { fields: d.fields }),
    });
  if (d.ops.length > 0) out.change(key, { c: "format", anchor: id, at: p.at, ops: d.ops });
  out.notes.push(...d.notes);
  return written(d.instead, printFace(faces.own, faces.style));
}

/** Texts whose faces were made shown, each with its span's face again, as a parsed line has it (line.ts prints it). */
const written = (tokens: Part, print: FaceOf): Part =>
  tokens.map((t): InlineToken => {
    if (t.t !== "text" && t.t !== "tab") return t;
    const read = readFace(print(t.look));
    const look = read === null || Object.keys(read).length === 0 ? {} : { look: read };
    return t.t === "tab"
      ? { t: "tab", ...look, ...(t.marks === undefined ? {} : { marks: t.marks }) }
      : { t: "text", text: t.text, marks: t.marks, ...look };
  });

/**
 * A new paragraph of the cell, after the last base paragraph paired before it, else before the cell's first. Its
 * operations once made: its indent, tab and alignment words where they differ from the paragraph it copies, and a
 * comment on its words, as "@0" (attach.ts newComment).
 */
function addPart(
  p: CellPlace,
  paired: number,
  made: NewCell,
  key: number,
  out: Collect,
  words: readonly string[],
): DocOp[] {
  const like = p.ids[0] as AnchorId;
  const after = paired < 0 ? null : (p.ids[paired] as AnchorId);
  const block = {
    text: made.text,
    like,
    ...(made.marks.length > 0 ? { marks: made.marks } : {}),
    ...(made.fields === undefined ? {} : { fields: made.fields }),
  };
  const before = after === null ? like : null;
  const fields =
    words.length === 0 ? {} : cellLookFields(p.looks.base[0] ?? [], words, styleAlign(p, like));
  const at = "@0" as AnchorId;
  const formats: DocOp[] =
    Object.keys(fields).length === 0 ? [] : [{ op: "set_paragraph", anchor: at, ...fields }];
  out.change(key, { c: "inserted", at: [p.at], after, before, blocks: [block], formats });
  return formats;
}

/** A cell paragraph's style's alignment as styles.md says it, else left: what its alignment word taken off leaves. */
function styleAlign(p: CellPlace, anchor: AnchorId): NonNullable<SetParagraph["align"]> {
  const block = p.view.base.blocks.get(anchor)?.block;
  const style = block !== undefined && "style" in block ? block.style : null;
  return (style === null ? null : styleSpacing(p.view.base, style)?.align) ?? "left";
}

/**
 * A paired paragraph's indent, tab and alignment words changed: a set_paragraph of them on it. A part written with no
 * head, neither its anchor nor words in [ ], is a cell's text written again and keeps its paragraph's look, unless its
 * words are the base's: then only its look words were taken off, and its own look goes, a hanging indent included.
 */
function lookPart(p: CellPlace, b: number, n: number, key: number, out: Collect): void {
  const words = p.looks.now[n] ?? [];
  const same = tokensMatchText(p.base[b] ?? []) === tokensMatchText(p.now[n] ?? []);
  if ((p.nowIds[n] ?? null) === null && words.length === 0 && !same) return;
  const anchor = p.ids[b] as AnchorId;
  const fields = cellLookFields(p.looks.base[b] ?? [], words, styleAlign(p, anchor));
  if (Object.keys(fields).length === 0) return;
  out.change(key, {
    c: "format",
    anchor,
    at: p.at,
    ops: [{ op: "set_paragraph", anchor, ...fields }],
  });
}
