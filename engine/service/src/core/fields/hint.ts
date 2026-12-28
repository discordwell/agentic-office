// The hint a control shows while it is empty (w:placeholder, ECMA-376 17.5.2.25): the words of the building block it
// names, which the file keeps in its glossary part.
import type { OpenDocument } from "@agentic-office/contracts";
import { isHintStyle } from "../constructs/write-fill.ts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { child, namedPart, related, wVal, type ControlProps, type Named, type WDoc } from "../wml/index.ts";
import { textContent } from "../xml/index.ts";

export interface Hint {
  readonly words: string;
  /** The id of the file's style for a hint; absent where it has none. */
  readonly style?: string;
}

const known = new WeakMap<OpenDocument, Map<string, Hint | null>>();

export function hintOf(doc: OpenDocument, wdoc: WDoc, n: Named, props: ControlProps): Hint | null {
  const holder = child(n, props.pr, "w:placeholder");
  const named = holder < 0 ? -1 : child(n, holder, "w:docPart");
  const name = named < 0 ? undefined : wVal(n, named);
  if (name === undefined) return null;
  const all = known.get(doc) ?? new Map<string, Hint | null>();
  known.set(doc, all);
  const had = all.get(name);
  if (had !== undefined) return had;
  const hint = hintNamed(doc, wdoc, name);
  all.set(name, hint);
  return hint;
}

function hintNamed(doc: OpenDocument, wdoc: WDoc, name: string): Hint | null {
  const g = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "glossaryDocument"));
  if (g === null) return null;
  for (let i = 0; i < g.t.count; i++) {
    if (g.name[i] !== "w:docPart" || (g.t.pair[i] ?? i) <= i) continue;
    const pr = child(g, i, "w:docPartPr");
    const own = pr < 0 ? -1 : child(g, pr, "w:name");
    if (own < 0 || wVal(g, own) !== name) continue;
    let words = "";
    for (let k = i; k < (g.t.pair[i] ?? i); k++) if (g.name[k] === "w:t") words += textContent(g.t, k);
    const style = [...wdoc.sheet.byId.keys()].find((id) => isHintStyle(wdoc.sheet, id));
    return words.trim() === "" ? null : { words, ...(style === undefined ? {} : { style }) };
  }
  return null;
}
