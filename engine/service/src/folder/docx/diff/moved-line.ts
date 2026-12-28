// A line moved with its anchor: its paragraph itself goes to the new place, each word in the run it was in
// (NewBlock.moved), and what the agent changed in the line, its words, look, style and marker, is written on it there,
// as the edits of a line that stayed. A line whose paragraph holds an object other than a picture or a field that goes
// with it is written as a new line instead.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderNote, FolderProblem } from "@agentic-office/contracts/folder";
import { atomText, refShown } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, NewBlock, SetParagraph } from "@agentic-office/types";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { diffBlock, type BlockContext } from "./block.ts";
import type { BlockLine } from "./line.ts";
import { kindOfLabel } from "./lists.ts";
import { lookChange } from "./looks.ts";
import { computes, newTokens } from "./new-text.ts";
import type { Entry } from "./seq.ts";

/** What a moved paragraph takes along (core/revisions/write/own-runs.ts), by the token the line shows: fields, pictures. */
const MOVING = /^⟦(?:field (?:REF|PAGEREF|NOTEREF|DOCPROPERTY|MERGEFIELD|DATE|SEQ)|picture)\b/u;

/**
 * Whether two texts hold the same objects in the same order, each one that goes with its paragraph, but for the
 * references that the line adds (new-refs.ts).
 */
function sameFields(was: readonly InlineToken[], now: readonly InlineToken[]): boolean {
  const held = (text: readonly InlineToken[]): string[] =>
    text.flatMap((t) => (t.t === "atom" ? [t.token] : []));
  const old = held(was).map(atomText);
  const added = held(now).filter((t) => {
    if (atomText(t) !== old[0]) return true;
    old.shift();
    return false;
  });
  const all = held(was).every((t) => MOVING.test(atomText(t)));
  return all && old.length === 0 && added.every((t) => (refShown(t) ?? "") !== "");
}

/**
 * Whether the paragraph of `was` itself goes where its line is moved to: its line holds no object but those that go
 * with it, and is no item but where it was one, of the kind the line shows. A line made an item picks its list at its
 * new place, as a new line.
 */
export function goesWhole(was: BaseEntry, line: Anchored, kind: Entry["kind"]): boolean {
  const { block, line: old } = was;
  if (old.kind !== "block" || line.kind !== "block" || !("text" in block)) return false;
  if (!sameFields(old.text, line.text)) return false;
  if (line.marker?.m !== "item") return true;
  const had = "list" in block ? kindOfLabel(block.list?.label ?? null) : null;
  return old.marker?.m === "item" && (kind === undefined || had === null || kind === had);
}

/** A moved line's paragraph, where it goes with its line, or null. */
export const movedWhole = (e: Entry): BaseEntry | null =>
  e.from !== undefined && goesWhole(e.from, e.line, e.kind) ? e.from : null;

/** What a line moved whole adds to its paragraph: no [ ] word its own line has, and no field, each its paragraph's. */
export function addedTo(line: BlockLine, from: BaseEntry): BlockLine {
  const was = from.line.kind === "block" ? from.line.meta : [];
  const text = line.text.filter((t) => t.t !== "atom");
  return { ...line, text, meta: line.meta.filter((m) => !was.includes(m)) };
}

/** An operation on block `a` as one on the new block "@j". */
export const on = (op: DocOp, a: AnchorId, self: AnchorId): DocOp =>
  "anchor" in op && op.anchor === a ? { ...op, anchor: self } : op;

/** `space` before the paragraph, that a table above it asks, where its line asks for none. */
function spaced(ops: readonly DocOp[], self: AnchorId, space: number): DocOp[] {
  if (space === 0) return [...ops];
  const at = ops.findIndex((o) => o.op === "set_paragraph" && o.anchor === self);
  const had = ops[at] as SetParagraph | undefined;
  if (had === undefined) return [{ op: "set_paragraph", anchor: self, spaceBefore: space }, ...ops];
  return ops.with(at, { spaceBefore: space, ...had });
}

/**
 * The block of a line moved whole (`from`), "@j" of its insert, and the operations its line's edits ask for on it.
 * `under`: the space a table above it asks (after-table.ts), 0 for none.
 */
export function movedLine(
  view: BaseView,
  e: Entry,
  from: BaseEntry,
  j: number,
  ctx: BlockContext,
  under: number,
): {
  readonly block: NewBlock;
  readonly formats: readonly DocOp[];
  readonly problems: readonly FolderProblem[];
  readonly notes: readonly FolderNote[];
} | null {
  const [was, line, b] = [from.line, e.line, from.block];
  if (was.kind !== "block" || line.kind !== "block" || !("text" in b)) return null;
  const self = `@${j}` as AnchorId;
  const { tokens, notes } = newTokens(line, e, computes(view, from.anchor));
  const now: BlockLine = { ...line, label: was.label, text: tokens };
  const edits = diffBlock(b, was, now, ctx);
  const look = lookChange(view, { ...e, line: now, base: from }, null);
  const text = edits.changes.find((c) => c.c === "text");
  const ops: DocOp[] = [
    ...(text === undefined
      ? []
      : [
          {
            op: "replace_text" as const,
            anchor: b.anchor,
            expect: text.before,
            replace: text.after,
            exact: text.exact,
            ...(text.marks === undefined ? {} : { marks: text.marks }),
            ...(text.fields === undefined ? {} : { fields: text.fields }),
            ...(text.words === undefined ? {} : { words: text.words }),
          },
        ]),
    ...[...(look === null ? [] : [look]), ...edits.changes].flatMap((c) =>
      c.c === "format" ? c.ops : [],
    ),
  ];
  return {
    block: {
      text: text === undefined ? b.text : text.after,
      like: from.anchor,
      copy: true,
      moved: true,
    },
    formats: spaced(
      ops.map((op) => on(op, b.anchor, self)),
      self,
      under,
    ),
    problems: edits.problems,
    notes: [...notes, ...edits.notes],
  };
}
