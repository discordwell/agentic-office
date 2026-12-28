// The font a character names, among those of its page's resources. Apart from what fonts.ts reads of them, which takes
// the whole object layer: PDFium's worker reads lines with this and nothing of that.
import type { ObjRef } from "@agentic-office/types";

/** The tag a subset's name starts with. */
export const SUBSET: RegExp = /^[A-Z]{6}\+/u;

/** The font PDFium names for a character: the resources' font whose /BaseFont, subset tag dropped, is that name. */
export function fontNamed(fonts: ReadonlyMap<ObjRef, string>, name: string): ObjRef | null {
  if (name === "") return null;
  for (const [ref, base] of fonts)
    if (base === name || base.replace(SUBSET, "") === name) return ref;
  return null;
}
