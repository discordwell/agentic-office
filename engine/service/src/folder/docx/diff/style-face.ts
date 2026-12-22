// A style's face on its line of styles.md: its font, its size and its marks, "Georgia 14 bold".
import { isFaceWord } from "@agentic-office/contracts/marks";

/**
 * A style's face as its line says it: "Georgia 14 bold", the font left out when the style names none; its size null
 * where the file gives the style none (style-change.ts againstUnsized).
 */
export interface Face {
  readonly font: string | null;
  readonly size: number | null;
  readonly marks: readonly string[];
}

/** A face as a line shows it, "Arial 20 bold", its size with the unit too, as body.md's lines write one. */
export const FACE: RegExp =
  /^(?:(.*\S) )?(\d+(?:\.\d+)?)(?: ?pt)?((?: (?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;

/** The face an item of a style's line writes; null for one that writes none. */
export function faceOf(item: string): Face | null {
  const m = FACE.exec(item);
  // "indent 18 pt" has a face's form and is none (marks/look.ts).
  if (m === null || !isFaceWord(`${m[1] ?? ""} ${m[2] ?? ""} pt`.trim())) return null;
  return { font: m[1] ?? null, size: Number(m[2]), marks: marksIn(m[3] ?? "") };
}

/** The mark words a face ends in, " bold italic", each a mark. */
export function marksIn(words: string): readonly string[] {
  const marks = words.trim();
  return marks === "" ? [] : marks.replace("struck through", "struck_through").split(" ");
}
