// Headings a break leaves alone at the foot of a page, as the file alone shows: a page break at the heading's end, a
// next-page section break right after it, or a next line that starts a page. A heading not kept with the next line is
// not named from its style: whether Word leaves it at a page's foot depends on where the page ends.
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import { keptByRun } from "../kept.ts";
import type { ViewBlock } from "../projection/model.ts";
import { mergePara, styleParaProps, type StyleSheet } from "../styles/index.ts";
import type { Drawn } from "./room.ts";

function startsWithBreak(b: ViewBlock): boolean {
  const first = b.body.k === "text" ? b.body.inline[0] : undefined;
  return first?.t === "atom" && first.atom === "page_break";
}

/** What ends the page right after a heading: a page break at its end, a section break, a next line that starts one. */
function breakAfter(sheet: StyleSheet, heading: ViewBlock, next: ViewBlock): string | null {
  const last = heading.body.k === "text" ? heading.body.inline.at(-1) : undefined;
  if (last?.t === "atom" && last.atom === "page_break")
    return "the page break at the end of the heading leaves it alone at the foot of its page: put the break before the heading";
  if (next.body.k === "section_mark" && !next.body.facts.startsWith("continuous"))
    return "the section break right after the heading starts a new page and leaves the heading alone at the foot of the one before: put the break before the heading";
  const own =
    next.source.k === "p" &&
    mergePara(styleParaProps(sheet, next.source.para.styleId), next.source.para.para).pageBreak ===
      true;
  return own || startsWithBreak(next)
    ? "the line after the heading starts a new page and leaves the heading alone at the foot of the one before: put the break before the heading"
    : null;
}

/** The body's headings a break leaves alone at a page's foot, each at its anchor. */
export function strandedHeadings(bound: BoundDoc): Drawn[] {
  const sheet = bound.view.wdoc.sheet;
  const body = bound.stories.find((s) => s.story.scope === "body");
  if (body === undefined) return [];
  const { story: { blocks }, anchors } = body;
  return [...strandedBy(blocks, [anchors, blocks.slice(1)], [sheet], (from, to) => strandedFrom(sheet, blocks, anchors, from, to))].flat();
}
const strandedBy = keptByRun<readonly Drawn[]>();

const strandedFrom = (sheet: StyleSheet, blocks: readonly ViewBlock[], anchors: readonly AnchorId[], from: number, to: number): Drawn[] =>
  blocks.slice(from, to).flatMap((b, i): Drawn[] => {
    const next = blocks[from + i + 1];
    const anchor = anchors[from + i];
    if (b.kind !== "heading" || b.body.k !== "text" || b.body.cell !== null) return [];
    if (b.body.text === "" || next === undefined || anchor === undefined) return [];
    const text = breakAfter(sheet, b, next);
    return text === null ? [] : [{ anchor, place: "heading", text }];
  });
