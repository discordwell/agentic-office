// A column of a Word file's text that begins a line lower than the one before it: the column break is the last thing of
// its paragraph, so the paragraph's end stands in the new column as an empty line above its words. A break that stands
// in their own paragraph, before them, leaves none.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, sectionProps, viewOf, type Named, type Piece } from "../../core/index.ts";
import { removes } from "../../core/revisions/read/shape.ts";
import { cut } from "./things.ts";
import { wordRead } from "./word-read.ts";

const isBlank = (p: Piece): boolean => p.k === "mark" || (p.k === "text" && p.text.trim() === "");
const isBreak = (p: Piece): boolean => p.k === "object" && p.construct === "break.page";
const toColumn = (p: Piece | undefined): boolean => p?.k === "object" && p.label === "column break" && !removes(p.revs);

/** How many columns the section has that holds token `at`. */
function columnsAt(n: Named, sections: readonly number[], at: number): number {
  const cols = child(n, sections.find((s) => s > at) ?? n.t.root, "w:cols");
  return cols < 0 ? 1 : Number(attr(n, cols, "w", "num") ?? 1);
}

/** The first words of each column that an empty line stands above, since its break ends the paragraph before. */
export function columnTops(doc: OpenDocument): string[] {
  const story = viewOf(doc).wdoc.stories.find((s) => s.scope === "body");
  if (story === undefined || !story.blocks.some((b) => b.k === "p" && b.pieces.some(toColumn))) return [];
  const sections = sectionProps(story.named);
  const { at } = wordRead(doc);
  return story.blocks.flatMap((b, k): string[] => {
    const next = story.blocks[k + 1];
    if (b.k !== "p" || next?.k !== "p" || b.sect >= 0 || next.pieces.some(isBreak)) return [];
    if (!toColumn(b.pieces.findLast((p) => !isBlank(p))) || columnsAt(story.named, sections, b.at) < 2) return [];
    const said = at.get(next.at)?.said ?? "";
    return said === "" ? [] : [cut(said, 40)];
  });
}
