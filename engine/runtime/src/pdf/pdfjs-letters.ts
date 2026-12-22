// The letters PDF.js shows on a page and those its font has no shape for, from the list of what it would paint: with
// its own drawing of letters on, it sends the outline of each letter of an embedded font beside that list.
import type { SecondLetters } from "@agentic-office/contracts";
import { OPS, type PDFPageProxy } from "pdfjs-dist/legacy/build/pdf.mjs";

interface Glyph {
  readonly unicode: string;
  readonly fontChar: string;
}
interface Font {
  readonly loadedName?: string;
  /** The file holds none of it, so a viewer draws its letters in one of its own. */
  readonly missingFile?: boolean;
  /** Its letters are drawings of the page's own kind. */
  readonly isType3Font?: boolean;
}

const OPENS: ReadonlySet<number> = new Set([OPS.save, OPS.paintFormXObjectBegin, OPS.beginGroup, OPS.beginAnnotation]);
const SHUTS: ReadonlySet<number> = new Set([OPS.restore, OPS.paintFormXObjectEnd, OPS.endGroup, OPS.endAnnotation]);
const SHOWS: ReadonlySet<number> = new Set([OPS.showText, OPS.showSpacedText]);

/** The name of the font an operator sets, null for one that sets none. */
function fontSet(op: number, args: readonly unknown[]): string | null {
  if (op === OPS.setFont) return String(args[0]);
  if (op !== OPS.setGState) return null;
  const set = (args[0] as readonly (readonly [string, unknown])[]).find(([key]) => key === "Font");
  return set === undefined ? null : String((set[1] as readonly unknown[])[0]);
}

export async function lettersOn(page: PDFPageProxy): Promise<SecondLetters> {
  const { fnArray, argsArray } = await page.getOperatorList();
  const held = (id: string): unknown => (page.commonObjs.has(id) ? page.commonObjs.get(id) : null);
  const hasShape = (font: Font, g: Glyph): boolean => {
    if (font.missingFile === true || font.isType3Font === true) return true;
    const outline = held(`${font.loadedName}_path_${g.fontChar}`) as { readonly path?: ArrayLike<number> } | null;
    return (outline?.path?.length ?? 0) > 0;
  };
  const outer: (Font | null)[] = [];
  let font: Font | null = null;
  let [text, blank] = ["", ""];
  fnArray.forEach((op, k) => {
    const args = (argsArray[k] ?? []) as readonly unknown[];
    const set = fontSet(op, args);
    if (set !== null) font = held(set) as Font | null;
    else if (OPENS.has(op)) outer.push(font);
    else if (SHUTS.has(op)) font = outer.pop() ?? font;
    else if (SHOWS.has(op))
      for (const g of args[0] as readonly (Glyph | number | null)[]) {
        if (g === null || typeof g === "number") continue;
        text += g.unicode;
        if (font !== null && !hasShape(font, g)) blank += g.unicode;
      }
  });
  return { text, blank };
}
