// What a batch's writers share (write.ts, table-write.ts): the revision ids, the anchors issued so far, each part's
// splices, and the effect being declared.
import type { ApplyContext, OpEffect } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import type { ConstructState } from "../constructs/index.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import { child, type Named, type WDoc } from "../wml/index.ts";
import type { XmlSplice } from "../xml/index.ts";

export type Mutable<T> = {
  -readonly [K in keyof T]-?: NonNullable<T[K]> extends readonly (infer E)[] ? E[] : T[K];
};

/** A paragraph mark's revision an operation asks for. */
export type MarkTag = "ins" | "del" | "moveFrom";

export interface Writer {
  readonly ctx: ApplyContext;
  readonly ids: RevisionIds;
  readonly issued: Set<AnchorId>;
  readonly parts: Map<PartName, { readonly n: Named; readonly splices: XmlSplice[] }>;
  readonly effect: Mutable<OpEffect>;
  readonly written: Set<AnchorId>;
  /** By part, then by paragraph: the mark revisions its paragraphs get, each with the operation that asked. */
  readonly marks: Map<PartName, Map<number, { tag: MarkTag; op: OpId }[]>>;
  /** The paragraphs the batch moves whole (movedName), each with the name its move's two halves share. */
  readonly moves: ReadonlyMap<string, string>;
  /** Blocks a direct-mode write removes that the tracked draft still shows, as a deleted column's cells. */
  readonly directDeleted: { op: OpId; anchor: AnchorId; text: string }[];
  /** The construct writer, which new blocks with links write through too. */
  constructs: ConstructState | null;
}

/** The name of the move that takes paragraph `p` of `part` away, or undefined. */
export const movedName = (w: Writer, part: PartName, p: number): string | undefined =>
  w.moves.get(`${part}|${p}`);

export function partOf(
  w: Writer,
  wdoc: WDoc,
  part: PartName,
): { readonly n: Named; readonly splices: XmlSplice[] } {
  let p = w.parts.get(part);
  if (p === undefined) {
    const n = wdoc.stories.find((s) => s.part === part)?.named;
    if (n === undefined) throw new RangeError(`no story is written in ${part}`);
    p = { n, splices: [] };
    w.parts.set(part, p);
  }
  return p;
}

/**
 * Asks for paragraph `p`'s mark to be marked `tag`, once. A mark that already carries one keeps it, as the cell
 * paragraph of a table or row this save inserted, tracked, does when a paragraph goes after it: a paragraph mark's
 * properties hold one w:ins and one w:del at most (ECMA-376 CT_ParaRPr).
 */
export function markFor(w: Writer, part: PartName, p: number, tag: MarkTag, op: OpId): void {
  const n = w.parts.get(part)?.n;
  if (n !== undefined && markHas(n, p, `w:${tag}`)) return;
  const byPara = w.marks.get(part) ?? new Map<number, { tag: MarkTag; op: OpId }[]>();
  w.marks.set(part, byPara);
  const tags = byPara.get(p) ?? [];
  if (!tags.some((x) => x.tag === tag)) tags.push({ tag, op });
  byPara.set(p, tags);
}

function markHas(n: Named, p: number, name: string): boolean {
  const pPr = child(n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  return rPr >= 0 && child(n, rPr, name) >= 0;
}
