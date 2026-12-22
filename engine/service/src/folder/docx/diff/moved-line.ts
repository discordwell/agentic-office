// A line moved with its anchor that keeps its list, style and marker: its paragraph itself goes to the new place, each
// word in the run it was in (NewBlock.moved), and what the agent changed in the line is written on it there, as the
// edits of a line that stayed. A line whose paragraph holds an object or a link is written as a new line instead.
import type { FolderNote, FolderProblem } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, NewBlock, SetParagraph } from "@agentic-office/types";
import type { BaseEntry, BaseView } from "./base.ts";
import { diffBlock, type BlockContext } from "./block.ts";
import type { BlockLine } from "./line.ts";
import { lookChange } from "./looks.ts";
import { computes, newTokens } from "./new-text.ts";
import type { Entry } from "./seq.ts";

/** A moved line's paragraph, whole where its runs alone hold its words, or null. */
export function movedWhole(e: Entry | undefined): BaseEntry | null {
  const from = e?.from;
  if (from === undefined || from.line.kind !== "block" || !("text" in from.block)) return null;
  return from.line.text.every((t) => t.t !== "atom" && t.t !== "link") ? from : null;
}

/** The line without the [ ] words its paragraph's own line has, which its runs carry with them. */
export function unfactedAs(line: BlockLine, from: BaseEntry): BlockLine {
  const was = from.line.kind === "block" ? from.line.meta : [];
  return { ...line, meta: line.meta.filter((m) => !was.includes(m)) };
}

/** An operation on block `a` as one on the new block "@j". */
const on = (op: DocOp, a: AnchorId, self: AnchorId): DocOp =>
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
