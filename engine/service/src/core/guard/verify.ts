// The effect guard: the reopened document, read through the anchors the write declared, must show what the effect
// says and nothing else. A changed block's declared text is its word regions applied, which ops/replace.ts has
// checked against the operation's own expect and replace, so the guard holds no second implementation of the
// operations. A table it made or reshaped keeps widths Word can lay out (widths.ts). An empty result means the
// write did what it said.
import type { DocState, EffectDiff, FormatEffect, OpEffect } from "@agentic-office/contracts";
import { shownFields } from "@agentic-office/contracts/marks";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, blocksOf, inOrder, type BoundDoc } from "../anchors/bind.ts";
import { keyedNotes } from "../anchors/note-names.ts";
import { commentDiffs } from "./comments.ts";
import { formatProblem } from "./format.ts";
import { widthDiffs } from "./widths.ts";
import { shownText } from "../projection/box-words.ts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import type { StyleSheet } from "../styles/index.ts";

type Expected =
  | { readonly k: "same"; readonly text: string; readonly sig: string; readonly loose: boolean }
  | { readonly k: "changed" | "inserted"; readonly text: string }
  | { readonly k: "formatted"; readonly text: string; readonly formats: readonly FormatEffect[] }
  | { readonly k: "deleted" };

/** What a block shows besides its text, which an operation on another block must not change. Computed labels,
 * pending changes and places are left out: they follow from blocks elsewhere. Its comments are judged against the
 * comment writes the effect declares (comments.ts). */
export function signature(b: ViewBlock, loose = false): string {
  const body = b.body;
  switch (body.k) {
    case "text":
      return JSON.stringify([
        b.kind,
        body.style,
        body.headingLevel,
        body.list?.listId,
        body.list?.level,
        body.facts.filter((f) => !loose || f !== "in_merged_cell"),
        loose ? null : body.cell?.row,
        loose ? null : body.cell?.column,
      ]);
    case "table":
      return JSON.stringify([
        b.kind,
        body.rows,
        body.columns,
        body.headerRow,
        body.merged,
        body.style,
      ]);
    case "row":
      return JSON.stringify([b.kind, body.cells.length, body.header]);
    case "cell":
      return loose
        ? JSON.stringify([b.kind, body.span, body.continues !== null])
        : JSON.stringify([b.kind, body.column, body.span, body.continues !== null]);
    case "opaque":
      return JSON.stringify([b.kind, body.construct, body.description]);
    case "section_mark":
      return JSON.stringify([b.kind, body.facts]);
  }
}

const textOf = (b: ViewBlock): string => shownText(b.body);

/** The table a block is in, by their anchors: a row's or a cell's, or a cell paragraph's. */
function tableOf(bound: BoundDoc, anchor: AnchorId): AnchorId | undefined {
  const at = bound.at.get(anchor);
  const s = at === undefined ? undefined : bound.stories[at.story];
  const body = s?.story.blocks[at?.block ?? -1]?.body;
  if (body?.k === "row" || body?.k === "cell") return s?.anchors[body.table];
  return body?.k === "text" ? s?.anchors[body.cell?.table ?? -1] : undefined;
}

/**
 * The anchors under a deleted block, which go with it: a row's cells and paragraphs, a table's rows; but for a section's
 * break, which a paragraph without its words holds still.
 */
function under(bound: BoundDoc, anchors: ReadonlySet<AnchorId>): AnchorId[] {
  const out: AnchorId[] = [];
  if (anchors.size === 0) return out;
  for (const s of bound.stories) {
    const gone = s.story.blocks.flatMap((b, i) =>
      anchors.has(s.anchors[i] ?? ("" as AnchorId)) ? [b.path] : [],
    );
    s.story.blocks.forEach((b, i) => {
      const inside = gone.some(
        (g) => b.path.length > g.length && g.every((x, k) => b.path[k] === x),
      );
      const a = s.anchors[i];
      if (inside && a !== undefined && b.kind !== "section_mark") out.push(a);
    });
  }
  return out;
}

/** The blocks an effect names of the draft before it, or of the write. */
const namedIn = (e: OpEffect): Set<AnchorId> =>
  new Set([
    ...(e.reshaped ?? []).map((r) => r.anchor),
    ...(e.copied ?? []).flatMap((c) => c.anchors),
    ...(e.made ?? []).map((m) => m.anchor),
    ...[...e.changed, ...e.inserted, ...e.deleted, ...e.formatted].map((x) => x.anchor),
    ...e.comments.flatMap((c) => [...(c.block === null ? [] : [c.block]), ...(c.gone ?? [])]),
  ]);

/** The blocks whose text can name another note after the write, though they show what they showed. */
const noted = (before: BoundDoc, after: BoundDoc): Set<AnchorId> =>
  [before, after].every((x) => x.view.wdoc.noteNumbers.size === 0)
    ? new Set()
    : new Set([...blocksOf(before)].flatMap(([anchor, b]) => (textOf(b).includes("⟦") ? [anchor] : [])));

/**
 * What each block of `before` should read after the write, but for those that nothing names and that `after` shows as
 * they were. `key` names each note token's note alike before and after the write, not by its number or its id
 * (anchors/note-names.ts).
 */
function expectations(
  before: BoundDoc,
  effect: OpEffect,
  key: (text: string) => string,
  after: BoundDoc,
): Map<AnchorId, Expected> {
  const out = new Map<AnchorId, Expected>();
  const text = (b: ViewBlock): string => key(textOf(b));
  const reshaped = new Set((effect.reshaped ?? []).map((r) => r.anchor));
  const [blocks, now, notes] = [blocksOf(before), blocksOf(after), noted(before, after)];
  const deleted = new Set(effect.deleted.map((d) => d.anchor));
  const inside = under(before, deleted);
  const named = new Set([...namedIn(effect), ...inside]);
  for (const anchor of inOrder(before, [...named, ...notes, ...blocks.against(now).map(([a]) => a)])) {
    const [b, is] = [blocks.get(anchor) as ViewBlock, now.get(anchor)];
    if (!named.has(anchor) && is?.body === b.body && is.kind === b.kind && !notes.has(anchor)) continue;
    // A reshaped table, row or cell keeps only its text; every other block of its table keeps all but its place.
    const loose = reshaped.has(tableOf(before, anchor) ?? ("" as AnchorId));
    out.set(
      anchor,
      reshaped.has(anchor)
        ? { k: "changed", text: text(b) }
        : { k: "same", text: text(b), sig: signature(b, loose), loose },
    );
  }
  // A copied story reads, block for block, as its source did.
  for (const c of effect.copied ?? [])
    c.from.forEach((from, i) => {
      const b = blocks.get(from);
      const anchor = c.anchors[i];
      if (b !== undefined && anchor !== undefined)
        out.set(anchor, { k: "same", text: text(b), sig: signature(b), loose: false });
    });
  // A made story is one empty paragraph.
  for (const m of effect.made ?? []) out.set(m.anchor, { k: "inserted", text: key("") });
  for (const c of effect.changed) out.set(c.anchor, { k: "changed", text: key(c.after) });
  // A block moved whole reads as it did where it stood.
  for (const i of effect.inserted)
    if (i.moved !== true) out.set(i.anchor, { k: "inserted", text: key(i.text) });
  for (const a of [...deleted, ...inside]) out.set(a, { k: "deleted" });
  for (const f of effect.formatted) {
    const was = out.get(f.anchor);
    const formats = was?.k === "formatted" ? [...was.formats, f] : [f];
    out.set(f.anchor, { k: "formatted", text: key(f.text), formats });
  }
  for (const c of effect.comments) {
    if (c.block !== null) out.set(c.block, { k: "inserted", text: c.text });
    for (const a of c.gone ?? []) out.set(a, { k: "deleted" });
  }
  return out;
}

function bind(state: DocState): BoundDoc | string {
  try {
    return bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return error.message;
    throw error;
  }
}

function judge(
  anchor: AnchorId,
  want: Expected,
  got: ViewBlock | undefined,
  byText: (text: string) => readonly AnchorId[],
  textOf: (b: ViewBlock) => string,
  sheet: StyleSheet,
): EffectDiff | null {
  if (want.k === "deleted")
    return got === undefined
      ? null
      : {
          anchor,
          what: "block_unexpected",
          detail: `a deleted block still reads ${JSON.stringify(textOf(got))}`,
        };
  if (got === undefined)
    return {
      anchor,
      what: "block_missing",
      detail: `the block that should read ${JSON.stringify(want.text)} is gone`,
    };
  const text = textOf(got);
  if (text !== want.text) {
    const other = byText(text).find((a) => a !== anchor);
    if (other !== undefined)
      return {
        anchor,
        what: "anchor_moved",
        detail: `{${anchor}} names the block that {${other}} should name: ${JSON.stringify(text)}`,
      };
    return {
      anchor,
      what: want.k === "same" ? "untouched_block_differs" : "changed_text_differs",
      detail: `reads ${JSON.stringify(text)}, not ${JSON.stringify(want.text)}`,
    };
  }
  if (want.k === "same" && signature(got, want.loose) !== want.sig)
    return {
      anchor,
      what: "untouched_block_differs",
      detail: `was ${want.sig}, is ${signature(got, want.loose)}`,
    };
  if (want.k === "formatted") {
    const problem = want.formats.map((f) => formatProblem(f, got, sheet)).find((x) => x !== null);
    if (problem !== undefined && problem !== null)
      return { anchor, what: "changed_text_differs", detail: problem };
  }
  return null;
}

/** Compares a reopened write with the draft before it and the effect the write declared. */
export const verifyEffect = (before: DocState, reopened: DocState, effect: OpEffect): readonly EffectDiff[] => atOnce(verifySteps(before, reopened, effect));

/** As verifyEffect, in steps. */
export function* verifySteps(before: DocState, reopened: DocState, effect: OpEffect): Steps<readonly EffectDiff[]> {
  const b = bind(before);
  if (typeof b === "string")
    return [
      {
        anchor: null,
        what: "block_unexpected",
        detail: `the draft before the write does not bind: ${b}`,
      },
    ];
  yield;
  const a = bind(reopened);
  if (typeof a === "string")
    return [
      {
        anchor: null,
        what: "block_unexpected",
        detail: `the reopened write does not bind its anchors: ${a}`,
      },
    ];
  yield;
  const [noteWas, noteNow] = keyedNotes(b, a);
  // A form field an op types reads as it shows once made.
  const was = (text: string): string => noteWas(shownFields(text));
  const now = (text: string): string => noteNow(shownFields(text));
  const [had, got] = [blocksOf(b), blocksOf(a)];
  yield;
  const want = expectations(b, effect, was, a);
  yield;
  let texts: ReadonlyMap<string | null, AnchorId[]> | null = null;
  const byText = (text: string): readonly AnchorId[] => {
    texts ??= Map.groupBy([...had.keys(), ...[...want.keys()].filter((anchor) => !had.has(anchor))], (anchor) => {
      const [w, block] = [want.get(anchor), had.get(anchor)];
      if (w !== undefined) return w.k === "deleted" ? null : w.text;
      return block === undefined ? null : was(textOf(block));
    });
    return texts.get(text) ?? [];
  };
  const out: EffectDiff[] = [];
  for (const [anchor, w] of want) {
    yield;
    const d = judge(anchor, w, got.get(anchor), byText, (x) => now(textOf(x)), a.view.wdoc.sheet);
    if (d !== null) out.push(d);
  }
  for (const [anchor, block, before] of got.against(had))
    if (block !== undefined && before === undefined && !want.has(anchor))
      out.push({
        anchor,
        what: "block_unexpected",
        detail: `a block the write did not declare reads ${JSON.stringify(textOf(block))}`,
      });
  const deleted = new Set(effect.deleted.map((d) => d.anchor));
  out.push(...commentDiffs(b, a, effect, new Set([...deleted, ...under(b, deleted)])));
  out.push(...widthDiffs(b, a, effect, (anchor) => tableOf(a, anchor)));
  // Where there are as many entries as blocks, each names one.
  for (const e of reopened.anchors.entries.length === got.size ? [] : reopened.anchors.entries)
    if (!got.has(e.anchor) && !want.has(e.anchor))
      out.push({
        anchor: e.anchor,
        what: "block_missing",
        detail: "an anchor of the write names no block",
      });
  return out;
}
