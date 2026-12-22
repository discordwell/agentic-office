// The headers and footers that leave the view with the references that named them: a section linked to the one before
// (section.ts), or a deleted section break whose references go no further (drop.ts).
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { attr, referencesOf, sectionProps, type Named } from "../wml/index.ts";
import type { Context } from "./targets.ts";
import type { Writer } from "./writer.ts";

export interface GoneBlock {
  readonly anchor: AnchorId;
  readonly text: string;
}

/** The blocks of each part the references `of` name and none but the references `drop` does. */
export function goneWith(
  c: Context,
  at: { readonly n: Named; readonly part: PartName },
  drop: readonly number[],
  of: readonly number[] = drop,
): GoneBlock[] {
  if (of.length === 0) return [];
  const byId = new Map(relationshipsOf(c.state.doc, at.part).map((r) => [r.id, r.part]));
  const partOfRef = (r: number): PartName | null =>
    byId.get(attr(at.n, r, "r", "id") ?? "") ?? null;
  const kept = new Set<PartName | null>();
  for (const s of sectionProps(at.n))
    for (const r of referencesOf(at.n, s)) if (!drop.includes(r)) kept.add(partOfRef(r));
  const gone = new Set(of.map(partOfRef).filter((p) => p !== null && !kept.has(p)));
  return c.bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const anchor = s.anchors[i];
      if (!gone.has(s.story.part) || anchor === undefined) return [];
      return [{ anchor, text: b.body.k === "text" ? b.body.text : "" }];
    }),
  );
}

/**
 * The headers and footers a deleted break takes along leave the draft its paragraph leaves: the tracked one when it
 * goes whole, else the one that accepts it (Writer.directDeleted).
 */
export function storiesGo(w: Writer, op: OpId, blocks: readonly GoneBlock[], whole: boolean): void {
  if (!whole && w.ctx.mode === "tracked") return;
  const into = whole ? w.effect.deleted : w.directDeleted;
  for (const b of blocks) if (!into.some((x) => x.anchor === b.anchor)) into.push({ op, ...b });
}
