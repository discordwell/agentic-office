// The file's own properties a reader and an accessibility checker read: the title, author and language of its core
// properties, each null when the file sets none.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, propertiesPart } from "../opc/index.ts";
import { textContent } from "../xml/access.ts";
import { kid } from "./xml.ts";

export const DC = "http://purl.org/dc/elements/1.1/";

export interface CoreProps {
  readonly title: string | null;
  readonly author: string | null;
  readonly language: string | null;
}

/** null when the file has no core properties, or none of the three is set. */
export function coreProps(doc: OpenDocument): CoreProps | null {
  const x = partXml(doc, propertiesPart(doc, "core"));
  if (x === undefined || !x.ok) return null;
  const t = x.xml.tokens;
  const of = (local: string): string | null => {
    const el = kid(t, t.root, local, DC);
    const text = el === undefined ? "" : textContent(t, el).trim();
    return text === "" ? null : text;
  };
  const props = { title: of("title"), author: of("creator"), language: of("language") };
  return Object.values(props).every((v) => v === null) ? null : props;
}
