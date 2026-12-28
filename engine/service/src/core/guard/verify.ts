// The effect guard: the reopened document, read through the anchors the write declared, must show what the effect
// says and nothing else. A changed block's declared text is its word regions applied, which ops/replace.ts has
// checked against the operation's own expect and replace, so the guard holds no second implementation of the
// operations. A table it made or reshaped keeps widths Word can lay out (widths.ts). An empty result means the
// write did what it said.
import type { DocState, EffectDiff, FormatEffect, OpEffect } from "@agentic-office/contracts";
import { shownFields } from "@agentic-office/contracts/marks";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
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
  | { readonly k: "deleted" }
  /** It shows after the write the very body it showed before. */
  | { readonly k: "still"; readonly block: ViewBlock };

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

function blocksOf(bound: BoundDoc): Map<AnchorId, ViewBlock> {
  const out = new Map<AnchorId, ViewBlock>();
  for (const s of bound.stories)
    s.story.blocks.forEach((b, i) => out.set(s.anchors[i] ?? ("" as AnchorId), b));
  return out;
}

/** Each block's table, by anchor: a table's own, a row's or a cell's, or a cell paragraph's. */
function tableOf(bound: BoundDoc): Map<AnchorId, AnchorId> {
  const out = new Map<AnchorId, AnchorId>();
  for (const s of bound.stories)
    s.story.blocks.forEach((b, i) => {
      const body = b.body;
      const at =
        body.k === "row" || body.k === "cell"
          ? body.table
          : body.k === "text"
            ? (body.cell?.table ?? -1)
            : -1;
      const own = s.anchors[i];
      const table = s.anchors[at];
      if (own !== undefined && table !== undefined) out.set(own, table);
    });
  return out;
}

/**
 * The anchors under a deleted block, which go with it: a row's cells and paragraphs, a table's rows; but for a section's
 * break, which a paragraph without its words holds still.
 */
function under(bound: BoundDoc, anchors: ReadonlySet<AnchorId>): AnchorId[] {
  const out: AnchorId[] = [];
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

/** Whether a block shows after the write the very body it showed before, with no object whose number or name may differ. */
const isStill = (b: ViewBlock, now: ViewBlock | undefined): boolean =>
  now !== undefined && now.body === b.body && now.kind === b.kind && !textOf(b).includes("⟦");

/**
 * What each block of `before` should read after the write. `key` names each note token's note alike before and after
 * the write, not by its number or its id (anchors/note-names.ts).
 */
function expectations(
  before: BoundDoc,
  effect: OpEffect,
  key: (text: string) => string,
  now: ReadonlyMap<AnchorId, ViewBlock>,
): Map<AnchorId, Expected> {
  const out = new Map<AnchorId, Expected>();
  const text = (b: ViewBlock): string => key(textOf(b));
  const reshaped = new Set((effect.reshaped ?? []).map((r) => r.anchor));
  const tables = tableOf(before);
  const blocks = blocksOf(before);
  for (const [anchor, b] of blocks) {
    if (!reshaped.has(anchor) && isStill(b, now.get(anchor))) {
      out.set(anchor, { k: "still", block: b });
      continue;
    }
    // A reshaped table, row or cell keeps only its text; every other block of its table keeps all but its place.
    const loose = reshaped.has(tables.get(anchor) ?? ("" as AnchorId));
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
  const deleted = new Set(effect.deleted.map((d) => d.anchor));
  for (const a of [...deleted, ...under(before, deleted)]) out.set(a, { k: "deleted" });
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
  if (want.k === "still") return null;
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
  const got = blocksOf(a);
  yield;
  const want = expectations(b, effect, was, got);
  yield;
  let texts: ReadonlyMap<string | null, AnchorId[]> | null = null;
  const byText = (text: string): readonly AnchorId[] => {
    texts ??= Map.groupBy(want.keys(), (anchor) => {
      const w = want.get(anchor) as Expected;
      return w.k === "deleted" ? null : w.k === "still" ? was(textOf(w.block)) : w.text;
    });
    return texts.get(text) ?? [];
  };
  const out: EffectDiff[] = [];
  for (const [anchor, w] of want) {
    yield;
    const d = judge(anchor, w, got.get(anchor), byText, (x) => now(textOf(x)), a.view.wdoc.sheet);
    if (d !== null) out.push(d);
  }
  for (const [anchor, block] of got)
    if (!want.has(anchor))
      out.push({
        anchor,
        what: "block_unexpected",
        detail: `a block the write did not declare reads ${JSON.stringify(textOf(block))}`,
      });
  const deleted = new Set(effect.deleted.map((d) => d.anchor));
  out.push(...commentDiffs(b, a, effect, new Set([...deleted, ...under(b, deleted)])));
  out.push(...widthDiffs(b, a, effect, tableOf(a)));
  for (const e of reopened.anchors.entries)
    if (!got.has(e.anchor) && !want.has(e.anchor))
      out.push({
        anchor: e.anchor,
        what: "block_missing",
        detail: "an anchor of the write names no block",
      });
  return out;
}
