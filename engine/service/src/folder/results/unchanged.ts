// What a save proves it left as it was, from v1's surface facts over every batch's receipt: a story or part is
// unchanged only when every receipt proves its bytes so, since a decided format change leaves a story's blocks alike.
// "Every other block" is said unless a table row or column came or went, which changes its table, a page change took a
// table with it, which changes its rows' cells, or a receipt formatted a block the document had that no line changed,
// as a new language of the document does the runs it re-marks: a block that came or went moves the lines after it,
// which `rewritten` names, and changes no other block. A comment is said only when its block did not change, nor, in a
// cell, its row or its table.
import type { Applied, ProjectedBlock } from "@agentic-office/contracts";
import type { FolderBase, FolderChange, Unchanged } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { keptWith } from "../../core/kept.ts";
import { blocksIn } from "../docx/diff/base.ts";
import { isHeaderFooter, noteCounts } from "../docx/render/notes.ts";

function anchorsOf(c: FolderChange): readonly AnchorId[] {
  switch (c.c) {
    case "deleted":
      return c.anchors;
    case "inserted":
      return [];
    case "rows":
    case "column":
      return [c.table];
    case "text":
    case "format":
    case "moved":
      return [c.anchor];
  }
}

/** The notes among blocks, and the blocks each comment on one of them changes with. */
interface Held {
  readonly notes: ReturnType<typeof noteCounts>;
  readonly threads: readonly (readonly AnchorId[])[];
}
const heldBy = keptWith<Held>();

function heldIn(blocks: readonly ProjectedBlock[]): Held {
  const rowOf = new Map(
    blocks.flatMap((b) =>
      b.kind === "row" ? b.cells.flat().map((a) => [a, b.anchor] as const) : [],
    ),
  );
  // A cell's comment changes with its row or its table, as a deleted one takes it.
  const threads = blocks.flatMap((b) =>
    "text" in b
      ? b.comments
          .filter((c) => c.replyTo === null)
          .map(() => [b.anchor, rowOf.get(b.anchor), b.inCell?.table].flatMap((a) => a ?? []))
      : [],
  );
  return { notes: noteCounts(blocks), threads };
}

export function unchangedOf(
  base: FolderBase,
  changes: readonly FolderChange[],
  receipts: readonly Applied[],
): Unchanged | null {
  if (receipts.length === 0) return null;
  const facts = receipts.flatMap((r) => r.surfaces);
  const proven = (key: string): boolean =>
    facts.some((f) => surfaceKey(f.surface) === key) &&
    facts.every((f) => surfaceKey(f.surface) !== key || (f.state === "proven_unchanged" && f.proof === "bytes_equal"));
  const stories = [
    ...new Set(facts.flatMap((f) => ("story" in f.surface ? [f.surface.story] : []))),
  ];
  const parts = [...new Set(facts.flatMap((f) => ("part" in f.surface ? [f.surface.part] : [])))];
  const each = blocksIn(base).map((blocks) => heldBy(blocks, [], () => heldIn(blocks)));
  const notes = {
    footnotes: each.reduce((n, p) => n + p.notes.footnotes, 0),
    endnotes: each.reduce((n, p) => n + p.notes.endnotes, 0),
  };
  const changed = new Set(changes.flatMap(anchorsOf));
  const threads = each.flatMap((p) => p.threads);
  const headers = stories.filter(isHeaderFooter);
  return {
    everyOtherBlock:
      changes.every(
        (c) =>
          c.c !== "rows" &&
          c.c !== "column" &&
          (c.c !== "deleted" || c.anchors.every((a) => base.blocks.get(a)?.block.kind !== "row")),
      ) &&
      receipts.every(
        (r) =>
          r.notes.every((n) => n.note !== "table_refit") &&
          r.changed.every(
            (u) => u.change !== "format" || changed.has(u.anchor) || !base.blocks.has(u.anchor),
          ),
      ),
    headersFooters: headers.length > 0 && headers.every((s) => proven(`story:${s}`)),
    footnotes: proven("story:fn") ? notes.footnotes : 0,
    endnotes: proven("story:en") ? notes.endnotes : 0,
    comments: {
      kept: threads.filter((as) => as.every((a) => !changed.has(a))).length,
      of: threads.length,
    },
    parts: parts.filter((p) => proven(`part:${p}`)).length,
  };
}

function surfaceKey(s: Applied["surfaces"][number]["surface"]): string {
  return "story" in s ? `story:${s.story}` : `part:${s.part}`;
}
