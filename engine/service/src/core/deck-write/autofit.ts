// A text box's stored shrink rewritten: its a:normAutofit at a scale, its line reduction dropped, so PowerPoint draws
// the box at that size; 100 drops the stored scale. Look's match and a text write's full size use it.
import { A, kid, P } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { readEl, withAttr, writeEl } from "./el.ts";

const AUTOFIT_ATTRS = ["fontScale", "lnSpcReduction"];

/** The piece element `el`'s a:normAutofit at `scale` percent; null when its body has none. */
export function autofitSplice(t: XmlTokens, el: number, scale: number): XmlSplice | null {
  const body = kid(t, el, "txBody", P);
  const pr = body === undefined ? undefined : kid(t, body, "bodyPr", A);
  const fit = pr === undefined ? undefined : kid(t, pr, "normAutofit", A);
  if (fit === undefined) return null;
  const kept = withAttr(readEl(t, fit), "lnSpcReduction", null, AUTOFIT_ATTRS);
  const value = scale >= 100 ? null : String(Math.round(scale * 1000));
  return {
    ...elementRange(t, fit),
    text: writeEl(withAttr(kept, "fontScale", value, AUTOFIT_ATTRS)),
  };
}
