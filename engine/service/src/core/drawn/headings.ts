// Headings Word can leave alone at the foot of a page: one whose paragraph is not kept with the next (its style has
// no keep with next, or its own look turns it off), and one a break right after it ends the page under.
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import type { ViewBlock } from "../projection/model.ts";
import { displayName, mergePara, styleParaProps, type StyleSheet } from "../styles/index.ts";
import type { Drawn } from "./cut.ts";

const ALONE = "Word can leave it alone at the foot of a page";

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

/** Why a heading is not kept with the paragraph after it, or null when it is. */
function notKept(sheet: StyleSheet, b: ViewBlock): string | null {
  if (b.source.k !== "p") return null;
  const para = b.source.para;
  const style = styleParaProps(sheet, para.styleId);
  if (mergePara(style, para.para).keepNext === true) return null;
  const name = displayName(sheet, para.styleId, "Normal");
  return style.keepNext === true
    ? `the heading's own look turns keep with next off, so ${ALONE}: write keep with next in its line's [ ]`
    : `the heading's style, ${name}, has no keep with next, so ${ALONE}: add keep with next to ${name}'s line in styles.md`;
}

/** The body's headings Word can leave alone at a page's foot, each at its anchor. */
export function strandedHeadings(bound: BoundDoc): Drawn[] {
  const sheet = bound.view.wdoc.sheet;
  const body = bound.stories.find((s) => s.story.scope === "body");
  if (body === undefined) return [];
  const blocks = body.story.blocks;
  return blocks.flatMap((b, i): Drawn[] => {
    const next = blocks[i + 1];
    const anchor = body.anchors[i];
    if (b.kind !== "heading" || b.body.k !== "text" || b.body.cell !== null) return [];
    if (b.body.text === "" || next === undefined || anchor === undefined) return [];
    const text = breakAfter(sheet, b, next) ?? notKept(sheet, b);
    return text === null ? [] : [{ anchor: anchor as AnchorId, place: "heading", text }];
  });
}
