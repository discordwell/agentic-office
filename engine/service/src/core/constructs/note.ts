// insert_note resolved: a note reference after the words, and a new footnote or endnote that holds the blocks. Word
// holds notes in the body only (inference), so a note on a header, footer, note or comment block is refused.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { InsertNote, OpId } from "@agentic-office/types";
import { ownBy, refuse, found, type Context, type Found } from "../ops/targets.ts";
import { edgeAt, type Edge } from "./edges.ts";
import { resolveNewLinks, textBlocks, type LinkSpan, type TextBlock } from "./new-links.ts";
import { issue, resolveWords, type Words } from "./words.ts";

export interface NotePlan {
  readonly k: "note";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly words: Words;
  readonly kind: "fn" | "en";
  /** Where the reference run goes: right after the words. */
  readonly at: Edge;
  readonly blocks: readonly TextBlock[];
  readonly links: readonly (readonly LinkSpan[])[];
}

const WHERE: Readonly<Record<string, string>> = {
  hdr: "a header",
  ftr: "a footer",
  fn: "a footnote",
  en: "an endnote",
  cmt: "a comment",
};

export function resolveNote(c: Context, op: InsertNote, index: number, id: OpId): Found<NotePlan> {
  const path = `ops[${index}]`;
  const words = resolveWords(c, op, index, path);
  if (!words.ok) return words;
  const w = words.value;
  const scope = w.target.block.scope;
  if (scope !== "body")
    return refuse(
      issue(
        `${path}.anchor`,
        `{${w.target.anchor}} is in ${WHERE[scope.replace(/\d+$/u, "")] ?? scope}, which holds no notes in Word`,
        "the anchor of a body block",
      ),
    );
  for (const [k, b] of op.blocks.entries())
    if (b.like !== undefined)
      return refuse(
        issue(`${path}.blocks[${k}].like`, "a note's blocks take the note style", "no like"),
      );
  const blocks = textBlocks(op.blocks, index, `${path}.blocks`);
  if (!blocks.ok) return blocks;
  const links = resolveNewLinks(c, op.blocks, `${path}.blocks`);
  if (!links.ok) return refuse(links.reason);
  const at = edgeAt({ words: w, own: ownBy(c.stamp), path }, w.span.to, "close");
  if (!("k" in at)) return refuse(at);
  return found({
    k: "note",
    index,
    op: id,
    notes: w.notes,
    words: w,
    kind: op.kind,
    at,
    blocks: blocks.value,
    links: links.spans,
  });
}
