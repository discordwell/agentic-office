// Reading the parts beside a worksheet for their holders: a part's source text, XML or not (a VML drawing need not be
// well formed, so it is read and spliced as text), its elements by local name at any depth, and the kept parts of one
// kind on a sheet.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import { partBytes, partXml } from "../../opc/index.ts";
import type { KeptPart, WorkbookModel } from "../../sml/index.ts";
import { isElement, type XmlTokens } from "../../xml/index.ts";
import { localOf } from "../sheet-xml.ts";

/** The text a holder's splices index: an XML part's source, or another part's bytes read as UTF-8. */
export function partSource(doc: OpenDocument, part: PartName): string {
  const xml = partXml(doc, part);
  if (xml !== undefined) {
    if (!xml.ok) throw new RangeError(`${part} does not read`);
    return xml.xml.tokens.source;
  }
  const b = partBytes(doc, part);
  if (b === undefined || !b.ok) throw new RangeError(`${part} does not read`);
  return new TextDecoder("utf-8").decode(b.bytes);
}

/** Every element named `local` inside `under`, itself included, in document order. */
export function descendantsNamed(t: XmlTokens, local: string, under: number = t.root): number[] {
  const end = t.pair[under] ?? under;
  const out: number[] = [];
  for (let i = under; i <= Math.max(under, end); i++)
    if (isElement(t, i) && localOf(t, i) === local) out.push(i);
  return out;
}

/** The kept parts of these kinds a sheet's relationships reach, whose holder shifts them. */
export function keptOn(
  model: WorkbookModel,
  sheet: SheetKey | null,
  kinds: readonly KeptPart["kind"][],
): KeptPart[] {
  return model.kept.filter(
    (k) => kinds.includes(k.kind) && k.shifts === "yes" && (sheet === null || k.sheet === sheet),
  );
}
