// A new block's runs with links: shared by new notes (write-notes.ts) and new blocks of insert_blocks
// (write-blocks.ts). A URL is related from the part the block is in.
import type { PartName } from "@agentic-office/types";
import { closeRevision, openRevision, runContent } from "../revisions/write/xml.ts";
import type { ConstructState } from "./host.ts";
import type { LinkSpan } from "./new-links.ts";
import { HYPERLINK_REL, linkClose, linkOpen, type Markup } from "./xml.ts";

/** The Hyperlink character style's id, when the sheet defines it. */
export function hyperlinkStyle(s: ConstructState): string | null {
  for (const x of s.host.wdoc.sheet.byId.values())
    if (x.type === "character" && (x.id === "Hyperlink" || x.name?.toLowerCase() === "hyperlink"))
      return x.id;
  return null;
}

/** A new block's runs, as tracked insertions, with its links around the words they name. */
export function linkedRuns(
  s: ConstructState,
  m: Markup,
  source: PartName,
  rPr: string,
  linkPr: string,
  text: string,
  links: readonly LinkSpan[],
): string {
  const { ids, ctx } = s.host;
  const piece = (t: string, pr: string): string =>
    t === ""
      ? ""
      : `${openRevision(m.w, "ins", ids, ctx.stamp)}<${m.w.el("r")}>${pr}${runContent(m.w, t)}</${m.w.el("r")}>${closeRevision(m.w, "ins")}`;
  let at = 0;
  let out = "";
  for (const l of links) {
    out += piece(text.slice(at, l.from), rPr);
    const rel =
      "url" in l.target ? s.relate(source, { type: HYPERLINK_REL, url: l.target.url }) : null;
    out += `${linkOpen(m, l.target, rel)}${piece(text.slice(l.from, l.to), linkPr)}${linkClose(m)}`;
    at = l.to;
  }
  return out + piece(text.slice(at), rPr);
}
