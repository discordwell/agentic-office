// The hint a control shows while it is empty (w:placeholder, ECMA-376 17.5.2.25): the words of the building block it
// names, which the file keeps in its glossary part.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { child, namedPart, related, wVal, type ControlProps, type Named, type WDoc } from "../wml/index.ts";
import { textContent } from "../xml/index.ts";

export interface Hint {
  readonly words: string;
  /** The look of a hint, w:rPr as written; "" where the file has no style for one. */
  readonly rPr: string;
}

const STYLE = "PlaceholderText";

export function hintOf(doc: OpenDocument, wdoc: WDoc, n: Named, props: ControlProps): Hint | null {
  const holder = child(n, props.pr, "w:placeholder");
  const named = holder < 0 ? -1 : child(n, holder, "w:docPart");
  const name = named < 0 ? undefined : wVal(n, named);
  const g = name === undefined ? null : namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "glossaryDocument"));
  if (g === null) return null;
  for (let i = 0; i < g.t.count; i++) {
    if (g.name[i] !== "w:docPart" || (g.t.pair[i] ?? i) <= i) continue;
    const pr = child(g, i, "w:docPartPr");
    const own = pr < 0 ? -1 : child(g, pr, "w:name");
    if (own < 0 || wVal(g, own) !== name) continue;
    let words = "";
    for (let k = i; k < (g.t.pair[i] ?? i); k++) if (g.name[k] === "w:t") words += textContent(g.t, k);
    const rPr = wdoc.sheet.byId.has(STYLE) ? `<w:rPr><w:rStyle w:val="${STYLE}"/></w:rPr>` : "";
    return words.trim() === "" ? null : { words, rPr };
  }
  return null;
}
