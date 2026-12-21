// The words a Word file's paragraphs, footnotes and endnotes hold that its drawing lacks, paragraph by paragraph. Not
// judged: what is deleted or hidden, a field's result, which a drawing works out, a header or footer, which prints
// where its section asks, and an object's label.
import type { OpenDocument } from "@agentic-office/contracts";
import { readDocument, type Piece, type Revision, type WBlock, type WPara } from "../core/wml/index.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";

const WHERE = { body: "the paragraph", fn: "the footnote", en: "the endnote" } as const;
/** Letters of a paragraph's start quoted to name it. */
const NAMED = 40;

const gone = (revs: readonly Revision[]): boolean =>
  revs.some((r) => r.kind === "del" || r.kind === "moveFrom");

function pieceText(p: Piece): string {
  if (p.k === "link") return p.children.map(pieceText).join("");
  if (p.k === "control") return gone(p.revs) ? "" : p.children.map(pieceText).join("");
  if (p.k !== "text") return " ";
  return gone(p.revs) || p.props.vanish === true ? "" : p.text;
}

/** A paragraph's own words, then those of each text box it anchors. */
function paraTexts(p: WPara): string[] {
  const boxes = p.pieces.flatMap((x) => (x.k === "object" && !gone(x.revs) ? blockTexts(x.inner) : []));
  return [p.pieces.map(pieceText).join(""), ...boxes];
}

function blockTexts(blocks: readonly WBlock[]): string[] {
  return blocks.flatMap((b) => {
    if (b.k === "p") return paraTexts(b);
    if (b.k === "sdt") return blockTexts(b.blocks);
    return b.rows.flatMap((r) =>
      r.mark?.kind === "del"
        ? []
        : r.cells.flatMap((c) => (c.vmerge === "continue" ? [] : blockTexts(c.blocks))),
    );
  });
}

const named = (text: string): string => {
  const words = text.trim().replace(/\s+/gu, " ");
  return words.length <= NAMED ? words : `${words.slice(0, NAMED).trimEnd()}…`;
};

export function wordLacks(doc: OpenDocument, pages: readonly ReadPage[]): Lacking[] {
  const shown = shownOn(pages);
  return readDocument(doc).stories.flatMap((s) => {
    if (s.scope !== "body" && s.scope !== "fn" && s.scope !== "en") return [];
    const where = WHERE[s.scope];
    return blockTexts(s.blocks).flatMap((text): Lacking[] => {
      const words = lackingWords([text], shown);
      return words.length === 0 ? [] : [{ where: `${where} "${named(text)}"`, words }];
    });
  });
}
