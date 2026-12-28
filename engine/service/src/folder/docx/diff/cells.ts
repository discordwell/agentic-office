// One cell's paragraphs against its base. A paragraph the agent's line names by its {anchor} pairs with that paragraph;
// the rest pair by their words, then by likeness, else by place, so a paragraph taken out of the middle is deleted and
// an edited one stays paired with its own base, whose marks its kept words keep. A cell keeps one paragraph, so its
// last paragraph taken out is emptied by the core and keeps its mark, as Word keeps a cell's end, and a delete of it
// under tracking is refused; direct, with a paragraph before it that stays, it goes whole.
import type { InlineToken } from "@agentic-office/contracts";
import type { CellForm, FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { readFace, tokensMatchText, type FaceOf } from "@agentic-office/contracts/marks";
import type { AnchorId, MarkSpan } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import { formKey, formStyle, itemLevel, type ItemRun, type PartRef } from "./cell-form.ts";
import {
  addPart,
  flushRun,
  formPart,
  newRun,
  sourceOf,
  styleOff,
  type PartMaker,
  type Run,
} from "./cell-new.ts";
import { cellAlts } from "./alt-lines.ts";
import { cellBoxes } from "./box-lines.ts";
import { pairedLast } from "./cell-end.ts";
import { byHand, itemRuns, numberedParts, withNumber } from "./cell-numbers.ts";
import { turnedParts } from "./cell-turned.ts";
import type { CellPart, Collect } from "./collect.ts";
import { printFace, shownFaces } from "./faces.ts";
import type { ListKind } from "./lists.ts";
import { cellLookFields } from "./own-look.ts";
import type { PartHead } from "./line.ts";
import type { Refusal } from "./problems.ts";
import { hasLines } from "./nested.ts";
import { diffText, withTrail } from "./text.ts";

type Part = readonly InlineToken[];
/** A new paragraph's text with its marks and the field tokens it copies (NewBlock.fields), as rows.ts makes it. */
export type NewCell = {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
  readonly fields?: readonly string[];
  /** The cell before it in its row covers it, so it is none of its own (NewBlock.covered). */
  readonly covered?: true;
};

/** Base paragraph b and agent paragraph n paired; null on one side: deleted, or new. */
export interface Pair {
  readonly b: number | null;
  readonly n: number | null;
}

/** A part's words, for likeness: letters and digits. */
const wordsOf = (t: string): string[] => t.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];

/** How alike two parts read, 0 to 1: the words they share over the words of the longer; two empty parts are alike. */
export function likeness(a: string, b: string): number {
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
  { b: gapB, n: gapN }: { readonly b: readonly number[]; readonly n: readonly number[] },
  text: (b: number) => boolean,
): Pair[] {
  const out: Pair[] = [];
  let from = 0;
  for (const n of gapN) {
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
  const cols = now.length + 1;
  const lcs = Array.from({ length: (was.length + 1) * cols }, () => 0);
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
  let [i, j] = [0, 0];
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

/**
 * The pairs of the cell's paragraphs. A part that names another place's paragraph is that one, moved here (cell-new.ts
 * sourceOf): it is paired with none, and stands after the part before it.
 */
function pairCell(p: CellPlace, text: (b: number) => boolean): readonly Pair[] {
  const stays = p.now.flatMap((_, n) => (sourceOf(p, n) === null ? [n] : []));
  const words = p.now.map(tokensMatchText);
  const pairs = pairAnchored(
    p.ids,
    stays.map((n) => p.nowIds[n] ?? null),
    p.base.map(tokensMatchText),
    stays.map((n) => words[n] ?? ""),
    text,
  ).map(({ b, n }) => ({ b, n: n === null ? null : (stays[n] ?? null) }));
  for (const n of p.now.keys())
    if (!stays.includes(n))
      pairs.splice(pairs.findLastIndex((x) => x.n === n - 1) + 1, 0, { b: null, n });
  return pairedLast(p, pairs, text);
}

/** Each cell's paragraphs of a row line as diffCell placed them (Collect.cellParts). */
export type Parts = readonly (readonly (CellPart | null)[])[];

/** A cell paragraph's own indent, tab, alignment and space words, as its base line and the agent's line give them. */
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
  /** Each base paragraph's and each of the agent's paragraphs' tag, marker and label. */
  readonly forms: {
    readonly base: readonly (CellForm | null)[];
    readonly now: readonly (CellForm | null)[];
  };
  /** The last paragraph of the cell above, which a list in this cell may go on from. */
  readonly above: PartRef | null;
  readonly at: LineAt;
  /** The line the row was on in the base, where a deleted paragraph was. */
  readonly was: LineAt;
  readonly ctx: BlockContext;
}

/** A cell's place, each of the agent's paragraphs read with its typed number, an item's taken off (cell-numbers.ts). */
export interface ReadCell extends CellPlace {
  readonly typed: readonly (string | null)[];
  /** The kind of the list each item the cell has leaves its own for, null for one that stays (cell-turned.ts). */
  readonly turned: readonly (ListKind | null)[];
  /** The run each stands in whose list a paragraph the cell has starts (cell-numbers.ts itemRuns). */
  readonly runs: readonly (ItemRun | null)[];
}

function readCell(p: CellPlace, pairs: readonly Pair[], out: Collect): ReadCell {
  const place = new Map(pairs.flatMap(({ b, n }) => (b === null || n === null ? [] : [[n, b]])));
  const own = new Map([...place].map(([n, b]) => [n, p.ids[b] as AnchorId]));
  const ids = p.now.map((_, n) => own.get(n) ?? p.nowIds[n] ?? null);
  const now = p.now.map((tokens, n) => ({ tokens, form: p.forms.now[n] ?? null }));
  const had = p.now.map((_, n) => {
    const b = place.get(n);
    return b === undefined ? null : { tokens: p.base[b] ?? [], form: p.forms.base[b] ?? null };
  });
  const moved = p.nowIds.some((id, n) => id !== null && !own.has(n) && p.ids.includes(id));
  const turned = turnedParts(now, had, moved);
  if (turned.kept) out.notes.push({ note: "label_left_out", at: p.at });
  const read = numberedParts(
    now.map((part, n) => ({
      ...(turned.parts[n] ?? part),
      item: had[n]?.form?.marker?.m === "item",
    })),
    byHand(p.view, ids),
  );
  const wasItem = (a: AnchorId): boolean => p.view.base.blocks.get(a)?.block.kind === "list_item";
  const becomes = read.map(({ form }, n) => {
    const a = own.get(n);
    return a !== undefined && itemLevel(form) !== null && !wasItem(a) ? a : null;
  });
  return {
    ...p,
    now: read.map((x) => x.tokens),
    forms: { base: p.forms.base, now: read.map((x) => x.form) },
    typed: read.map((x, n) => turned.parts[n]?.typed ?? x.typed),
    turned: p.now.map((_, n) => turned.parts[n]?.turned ?? null),
    runs: itemRuns(read, becomes, read.map((x, n) => ids[n] === null || (!own.has(n) && x.typed !== null))),
  };
}

/**
 * What one cell's paragraphs write: text edits, form changes, deletions and runs of new paragraphs (cell-new.ts); the
 * place as it can be written; and where each of the agent's paragraphs went, which a comment on its words follows.
 */
export function diffCell(
  place: CellPlace,
  out: Collect,
  refused: Refusal[],
  newPart: PartMaker,
): { readonly parts: Part[]; readonly heads: PartHead[]; readonly placed: (CellPart | null)[] } {
  const key = out.key(place.at);
  const can = place.ctx.expressible;
  const boxed = can.has("set_box") ? cellBoxes(place, key, out, refused) : place;
  const p = can.has("set_alt") ? cellAlts(boxed, key, out) : boxed;
  const parts: Part[] = [];
  const heads: PartHead[] = [];
  const placed: (CellPart | null)[] = p.now.map(() => null);
  const gone: number[] = [];
  let paired = -1;
  let before = p.above;
  let run: Run | null = null;
  const text = (b: number): boolean => {
    const x = p.view.base.blocks.get(p.ids[b] as AnchorId)?.block;
    return x !== undefined && "text" in x;
  };
  const pairs = pairCell(p, text);
  // Where none of the cell's paragraphs stays, the new ones go after them, so the cell keeps no empty one.
  const last = pairs.some(({ b, n }) => b !== null && n !== null) ? -1 : p.ids.length - 1;
  const read = readCell(p, pairs, out);
  for (const { b, n } of pairs) {
    if (n !== null) {
      const id = b === null ? null : (p.ids[b] ?? null);
      heads.push({ id, look: p.looks.now[n] ?? [], form: p.forms.now[n] ?? null });
    }
    if (b !== null && n !== null) {
      flushRun(p, run, key, out);
      run = null;
      paired = b;
      placed[n] = { anchor: p.ids[b] as AnchorId };
      parts.push(withNumber(read.typed[n] ?? null, editPart(read, b, n, key, out, refused)));
      lookPart(p, b, n, key, out);
      before = formPart(read, b, n, key, out, before);
    } else if (b !== null) gone.push(b);
    else if (n !== null) {
      run ??= newRun(p, paired < 0 ? last : paired);
      const made = addPart(read, n, run, before, out, newPart);
      parts.push(made.part);
      if (made.refused !== null) refused.push(made.refused);
      placed[n] = made.placed;
      before = made.ref;
    }
  }
  flushRun(p, run, key, out);
  // A table whose lines follow its row goes with them (nested.ts), not with its ⟦table⟧ alone.
  const anchors = gone.map((b) => p.ids[b] as AnchorId).filter((a) => !hasLines(p.view, a));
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
      ...(d.words.length === 0 ? {} : { words: d.words }),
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
 * A paired paragraph's own look words changed: a set_paragraph of them on it. A part written with no
 * head, neither its anchor nor words in [ ], is a cell's text written again and keeps its paragraph's look, unless its
 * words are the base's: then only its look words were taken off, and its own look goes, a hanging indent included.
 */
function lookPart(p: CellPlace, b: number, n: number, key: number, out: Collect): void {
  const words = p.looks.now[n] ?? [];
  const same = tokensMatchText(p.base[b] ?? []) === tokensMatchText(p.now[n] ?? []);
  if ((p.nowIds[n] ?? null) === null && words.length === 0 && !same) return;
  const anchor = p.ids[b] as AnchorId;
  const [had, form] = [p.forms.base[b] ?? null, p.forms.now[n] ?? null];
  const restyled = formKey(had) !== formKey(form);
  const fields = cellLookFields(
    p.looks.base[b] ?? [],
    words,
    styleOff(p, anchor),
    (k) => restyled || p.view.movedLooks?.has(k) === true,
  );
  if (Object.keys(fields).length === 0) return;
  const style = formStyle(p.view, form);
  out.change(key, {
    c: "format",
    anchor,
    at: p.at,
    ops: [{ op: "set_paragraph", anchor, ...fields }],
    ...(style === undefined ? {} : { style }),
  });
}
