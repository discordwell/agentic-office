// New paragraphs whose words carry links (NewBlock.links in insert_blocks): each paragraph's properties and mark as
// newParagraphs writes them, then its runs as tracked insertions with each link around its words. A URL is related
// from the part the paragraph is in.
import type { PartName } from "@agentic-office/types";
import { newParagraphs, propsOf } from "../revisions/write/index.ts";
import type { ParagraphLike } from "../revisions/write/blocks.ts";
import type { Named } from "../wml/index.ts";
import type { ConstructState } from "./host.ts";
import type { LinkSpan } from "./new-links.ts";
import { hyperlinkStyle, linkedRuns } from "./write-runs.ts";
import { markupAt, styledProps } from "./xml.ts";

/** newParagraphs, with each block's links. */
export function linkedParagraphs(
  s: ConstructState,
  part: PartName,
  n: Named,
  at: number,
  likes: readonly ParagraphLike[],
  texts: readonly string[],
  links: readonly (readonly LinkSpan[])[],
  endOf: number | null,
): string {
  const { ids, ctx } = s.host;
  const m = markupAt(n, at);
  const close = `</${m.w.el("p")}>`;
  return texts
    .map((text, k) => {
      const like = likes[k] ?? null;
      const last = k === texts.length - 1;
      const shell = newParagraphs(n, at, [like], [""], ids, ctx.stamp, last ? endOf : null);
      const props = propsOf(n, like);
      const mark = props.slice(props.lastIndexOf("|") + 1);
      const rPr = mark === "" ? "" : `<${m.w.el("rPr")}>${mark}</${m.w.el("rPr")}>`;
      const style = hyperlinkStyle(s);
      const plain = mark.replace(/<[\w.-]*:?rStyle\b[^>]*\/>/gu, "");
      const linkPr =
        style === null
          ? rPr
          : `${styledProps(m, style, null).slice(0, -`</${m.w.el("rPr")}>`.length)}${plain}</${m.w.el("rPr")}>`;
      const runs = linkedRuns(s, m, part, rPr, linkPr, text, links[k] ?? []);
      return `${shell.slice(0, shell.length - close.length)}${runs}${close}`;
    })
    .join("");
}
