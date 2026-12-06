// In-memory stand-ins for the two seams readPdf takes: anchors numbered in the order they are asked for, the same key
// always answering the same anchor, and a form reader that reads no form. Test code only: core/anchors/pdf.ts mints
// the real anchors, and core/pdf/form reads the form.
import { ANCHOR_ALPHABET, anchorWithCheck, type AnchorId } from "@agentic-office/types";
import type { PdfAnchorKey, PdfAnchors, PdfFormReader } from "../model.ts";

const body = (n: number): string => {
  let out = "";
  for (let k = 4; k >= 0; k--) out += ANCHOR_ALPHABET[(n >>> (5 * k)) & 31] ?? "0";
  return out;
};

export function countingAnchors(): PdfAnchors & { readonly issued: ReadonlyMap<string, AnchorId> } {
  const issued = new Map<string, AnchorId>();
  return {
    issued,
    anchorOf(key: PdfAnchorKey): AnchorId {
      const k = JSON.stringify(key);
      const known = issued.get(k);
      if (known !== undefined) return known;
      const a = anchorWithCheck(body(issued.size + 1));
      issued.set(k, a);
      return a;
    },
  };
}

/** No form: for checks of everything but the form. */
export const noForm: PdfFormReader = () => Promise.resolve(null);
