// A style's face on its line of styles.md: its font, its size and its marks, "Georgia 14 bold", or its font as a line of
// the text names one, "font Georgia · 14"; and one script's font, "East Asian font SimSun", where those of the
// document's scripts differ.
import type { RunLook } from "@agentic-office/contracts";
import { isFaceWord, readFace, SCRIPTS, type Script } from "@agentic-office/contracts/marks";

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
  /^(?:font )?(?:(.*\S) )?(\d+(?:\.\d+)?)(?: ?pt)?((?: (?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;

/** A font alone, as a line of the text names one, "font Georgia". */
const NAMED = /^font (.+?)((?: (?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;

/** The face an item of a style's line writes, its size null for a font alone; null for an item that writes none. */
export function faceOf(item: string): Face | null {
  const m = FACE.exec(item);
  const named = m === null ? NAMED.exec(item) : null;
  if (named !== null) return { font: named[1] ?? null, size: null, marks: marksIn(named[2] ?? "") };
  // "indent 18 pt" has a face's form and is none (marks/look.ts).
  if (m === null || !isFaceWord(`${m[1] ?? ""} ${m[2] ?? ""} pt`.trim())) return null;
  return { font: m[1] ?? null, size: Number(m[2]), marks: marksIn(m[3] ?? "") };
}

/** Two items of a line that write one face between them, a font alone and a size, as that face; null for any others. */
export function bothOf(a: Face, b: Face | null): Face | null {
  if (b === null || (a.font === null) === (b.font === null) || (a.size === null) === (b.size === null)) return null;
  return { font: a.font ?? b.font, size: a.size ?? b.size, marks: [...new Set([...a.marks, ...b.marks])] };
}

/** One script's typeface as a line names it, with the size and the marks written after it; null for any other item. */
export function scriptFace(item: string): (Face & { readonly script: Script; readonly font: string }) | null {
  const look: RunLook = readFace(item) ?? {};
  const script = SCRIPTS.find((s) => look[s] !== undefined);
  const named = script === undefined ? undefined : look[script];
  if (script === undefined || named === undefined) return null;
  const sized = FACE.exec(named);
  const font = sized?.[1];
  return font === undefined
    ? { script, font: named, size: look.size ?? null, marks: [] }
    : { script, font, size: Number(sized?.[2]), marks: marksIn(sized?.[3] ?? "") };
}

/** The mark words a face ends in, " bold italic", each a mark. */
export function marksIn(words: string): readonly string[] {
  const marks = words.trim();
  return marks === "" ? [] : marks.replace("struck through", "struck_through").split(" ");
}
