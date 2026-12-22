// New words with a letter the line's own font does not hold, as the part of a font a file embeds holds the letters the
// file printed and no others. The whole word is then set in one other font at the same size, so no word is drawn in
// two: the same face elsewhere in the file, the machine's own of that name or the likest one, or one every reader has.
import type { DrawFont } from "../fill/fonts.ts";
import { nameOf, type ObjectDoc } from "../objects/index.ts";
import type { Fonts } from "../print/choose.ts";
import { lookOfLetters } from "../print/look.ts";
import { regionOf } from "../print/script.ts";
import { nameKey } from "../print/shelf.ts";
import { PartFont } from "../face/part.ts";
import { at, resolve } from "../read/index.ts";
import type { NewWords, Stand } from "./lay.ts";
import type { Edit } from "./diff.ts";
import type { LineChange, Page } from "./page.ts";

/** Words set in another font than those they replace: which it is, and the one whose part in the file lacks letters of them. */
export interface StandIn {
  readonly text: string;
  readonly used: string;
  readonly wanted: string;
  readonly lacks: readonly string[];
}

/** The letters the fonts of a block's lines were found to lack, which tell the edits to set as whole words elsewhere. */
export class Lacking {
  private readonly letters = new Set<string>();
  in(text: string): boolean {
    return [...text].some((ch) => this.letters.has(ch));
  }
  /** Whether any of the letters is news. */
  learn(letters: readonly string[]): boolean {
    const had = this.letters.size;
    for (const ch of letters) this.letters.add(ch);
    return this.letters.size > had;
  }
  /** The edit whole where it needs another font, else as `trimmed` cuts it. */
  whole(e: Edit, trimmed: (e: Edit) => Edit): Edit {
    return this.in(e.text) ? e : trimmed(e);
  }
}

/** The bare name of a font, without the mark of a part. */
const bare = (font: DrawFont): string => (font instanceof PartFont ? font.family : font.baseFont).replace(/^[A-Z]{6}\+/u, "");

/** Sets words of a line of page `p` in another font than their own, for the letters `lacking` holds. */
export function standsIn(doc: ObjectDoc, p: Page, line: number, o: { readonly fonts: Fonts; readonly lacking: Lacking; readonly lang: string | null }): Stand {
  return (text, own, like) => {
    // A Type 3 font has a size of its own making, which no other font's letters go by.
    if (!o.lacking.in(text) || nameOf(at(doc, resolve(doc, own.entry), "Subtype")) === "Type3") return null;
    const look = lookOfLetters(doc, p, line, [like.i]);
    if (look === null) return null;
    const set = o.fonts.set(text, "", look, null, regionOf(text, p.page.lines[line]?.text ?? "", o.lang));
    return "missing" in set ? null : set.runs.map((r) => ({ font: r.font, letters: r.letters.map((l) => ({ ch: l.ch, code: l.code < 0 ? null : l.code })) }));
  };
}

/** The words of a laid line that stand in another face than the letters they replace. */
export function standIns(c: LineChange, lacks: (text: string) => readonly string[]): StandIn[] {
  return c.laid.words.flatMap((w: NewWords): StandIn[] => {
    const own = c.line.letters[w.like]?.glyphs[0]?.show.state.font ?? null;
    if (own === null || own === w.font) return [];
    const [wanted, used] = [bare(own), bare(w.font)];
    const names = w.font instanceof PartFont ? w.font.names : [w.font.baseFont];
    if (names.some((n) => nameKey(n) === nameKey(wanted))) return [];
    const text = w.letters.map((l) => l.ch).join("");
    return [{ text, used, wanted, lacks: lacks(text) }];
  });
}
