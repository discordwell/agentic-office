// A placeholder's line that starts a pieces block or a drawing, `content · text 14 pt: pieces · row`, gives the block its
// place and nothing else: the answer names each fact on it that is not written, with where that is set.
import { allPieces, parseSlide, type PieceNode } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { isMeasured } from "./facts.ts";
import { knownOf, type DeckBase } from "./folder.ts";

const SET_BY = {
  pieces: "ao gives its pieces one look and one size that fits their place, and each piece's own line takes another once it is saved",
  drawing: "its lines of SVG set their own sizes and colours",
} as const;

const blockOf = (p: PieceNode): keyof typeof SET_BY | null =>
  p.anchor !== null || p.kind !== "placeholder" ? null : /^pieces\b/u.test(p.text ?? "") ? "pieces" : p.drawn.length > 0 ? "drawing" : null;

export function blockFacts(base: DeckBase, files: ReadonlyMap<string, string>): Noted[] {
  return [...files].flatMap(([file, text]) => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [];
    return allPieces(parseSlide(text, knownOf(base), base.layouts).pieces).flatMap((p) => {
      const block = blockOf(p);
      const facts = block === null ? [] : p.facts.filter((f) => !isMeasured(f));
      if (block === null || facts.length === 0) return [];
      const said = facts.map((f) => `\`${f}\``).join(", ");
      const note = `${said} ${facts.length === 1 ? "is" : "are"} not written: a ${block === "pieces" ? "pieces block" : block} takes no such fact; ${SET_BY[block]}`;
      return [{ at: { file, line: p.line }, note }];
    });
  });
}
