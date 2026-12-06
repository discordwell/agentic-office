// [Content_Types].xml (ECMA-376 Part 2): a default per extension, and a type named for a part.
import type { PartName } from "@agentic-office/types";
import { attribute, childElements, localName, namespaceOf, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { partKey } from "./part-name.ts";

export const CONTENT_TYPES_PART = "/[Content_Types].xml" as PartName;
const NAMESPACE = "http://schemas.openxmlformats.org/package/2006/content-types";

export interface ContentTypes {
  /** By lower-case extension. */
  readonly defaults: ReadonlyMap<string, string>;
  /** By part key. */
  readonly named: ReadonlyMap<string, string>;
}
export type ContentTypesResult =
  | { readonly ok: true; readonly types: ContentTypes }
  | { readonly ok: false; readonly detail: string };

export function parseContentTypes(t: XmlTokens): ContentTypesResult {
  if (localName(tagName(t, t.root)) !== "Types" || namespaceOf(t, t.root) !== NAMESPACE)
    return { ok: false, detail: "the root element is not a content types list" };
  const defaults = new Map<string, string>();
  const named = new Map<string, string>();
  for (const i of childElements(t, t.root)) {
    if (namespaceOf(t, i) !== NAMESPACE) continue;
    const kind = localName(tagName(t, i));
    const type = attribute(t, i, "ContentType");
    if (kind === "Default") {
      const extension = attribute(t, i, "Extension");
      if (extension === undefined || type === undefined)
        return { ok: false, detail: "a Default without Extension or ContentType" };
      defaults.set(extension.toLowerCase(), type);
    } else if (kind === "Override") {
      const part = attribute(t, i, "PartName");
      if (part === undefined || type === undefined)
        return { ok: false, detail: "an Override without PartName or ContentType" };
      named.set(partKey(part), type);
    }
  }
  return { ok: true, types: { defaults, named } };
}

export function contentTypeOf(types: ContentTypes, part: PartName): string | null {
  const named = types.named.get(partKey(part));
  if (named !== undefined) return named;
  const file = part.slice(part.lastIndexOf("/") + 1);
  const dot = file.lastIndexOf(".");
  return dot === -1 ? null : (types.defaults.get(file.slice(dot + 1).toLowerCase()) ?? null);
}
