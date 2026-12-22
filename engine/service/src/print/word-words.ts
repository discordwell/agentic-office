// The words a Word file's paragraphs, footnotes and endnotes hold that its drawing lacks, paragraph by paragraph, and
// the faces its words are set in. Not judged: what is deleted or hidden, a field's result, which a drawing works out,
// a header or footer's words, which print where its section asks, and an object's label.
import type { OpenDocument } from "@agentic-office/contracts";
import { readDocument, type Piece, type Revision, type WBlock, type WPara } from "../core/wml/index.ts";
import type { FaceText } from "./fonts.ts";
import { lackingWords, shownOn, type Lacking } from "./held.ts";
import type { ReadPage } from "./pages-read.ts";

const WHERE = { body: "the paragraph", fn: "the footnote", en: "the endnote" } as const;
/** Letters of a paragraph's start quoted to name it. */
const NAMED = 40;

const gone = (revs: readonly Revision[]): boolean =>
  revs.some((r) => r.kind === "del" || r.kind === "moveFrom");

/** A piece's words that print, each run with its face, "" where the file names none. */
function pieceRuns(p: Piece): FaceText[] {
  if (p.k === "link") return p.children.flatMap(pieceRuns);
  if (p.k === "control") return gone(p.revs) ? [] : p.children.flatMap(pieceRuns);
  if (p.k !== "text") return [{ face: "", text: " " }];
  return gone(p.revs) || p.props.vanish === true ? [] : [{ face: p.props.font ?? "", text: p.text }];
}

/** A paragraph's own runs, then those of each text box it anchors. */
function paraRuns(p: WPara): FaceText[][] {
  const boxes = p.pieces.flatMap((x) => (x.k === "object" && !gone(x.revs) ? blockRuns(x.inner) : []));
  return [p.pieces.flatMap(pieceRuns), ...boxes];
}

function blockRuns(blocks: readonly WBlock[]): FaceText[][] {
  return blocks.flatMap((b) => {
    if (b.k === "p") return paraRuns(b);
    if (b.k === "sdt") return blockRuns(b.blocks);
    return b.rows.flatMap((r) =>
      r.mark?.kind === "del"
        ? []
        : r.cells.flatMap((c) => (c.vmerge === "continue" ? [] : blockRuns(c.blocks))),
    );
  });
}

const named = (text: string): string => {
  const words = text.trim().replace(/\s+/gu, " ");
  return words.length <= NAMED ? words : `${words.slice(0, NAMED).trimEnd()}…`;
};

const equationsAmong = (pieces: readonly Piece[]): number =>
  pieces.reduce((n, p) => {
    if (p.k === "link") return n + equationsAmong(p.children);
    if (p.k === "control") return gone(p.revs) ? n : n + equationsAmong(p.children);
    if (p.k !== "object" || gone(p.revs)) return n;
    return n + (p.label.startsWith("equation") ? 1 : equationsUnder(p.inner));
  }, 0);

const equationsUnder = (blocks: readonly WBlock[]): number =>
  blocks.reduce((n, b) => {
    if (b.k === "p") return n + equationsAmong(b.pieces);
    if (b.k === "sdt") return n + equationsUnder(b.blocks);
    const cells = b.rows.flatMap((r) => (r.mark?.kind === "del" ? [] : r.cells));
    return n + cells.reduce((m, c) => m + equationsUnder(c.blocks), 0);
  }, 0);

/** The equations the file prints. */
export const equationsPrinted = (doc: OpenDocument): number =>
  readDocument(doc).stories.reduce((n, s) => n + equationsUnder(s.blocks), 0);

/** The file's words that print, its headers' and footers' too. */
export const wordFaces = (doc: OpenDocument): FaceText[] =>
  readDocument(doc).stories.flatMap((s) => blockRuns(s.blocks).flat());

export function wordLacks(doc: OpenDocument, pages: readonly ReadPage[]): Lacking[] {
  const shown = shownOn(pages);
  return readDocument(doc).stories.flatMap((s) => {
    if (s.scope !== "body" && s.scope !== "fn" && s.scope !== "en") return [];
    const where = WHERE[s.scope];
    return blockRuns(s.blocks).flatMap((runs): Lacking[] => {
      const text = runs.map((r) => r.text).join("");
      const words = lackingWords([text], shown);
      return words.length === 0 ? [] : [{ where: `${where} "${named(text)}"`, words }];
    });
  });
}
