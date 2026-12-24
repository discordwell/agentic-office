// Relationships parts (ECMA-376 Part 2): how one part reaches another.
import type { PartName } from "@agentic-office/types";
import { attribute, childElements, localName, namespaceOf, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { resolveTarget } from "./part-name.ts";

const NAMESPACE = "http://schemas.openxmlformats.org/package/2006/relationships";

export interface Relationship {
  readonly id: string;
  readonly type: string;
  /** The target as written, an external one's address without the line breaks a reference in it holds. */
  readonly target: string;
  readonly external: boolean;
  /** The part an internal target names, or null for an external one. */
  readonly part: PartName | null;
}
export type RelationshipsResult =
  | { readonly ok: true; readonly relationships: readonly Relationship[] }
  | { readonly ok: false; readonly detail: string };

/** The relationships whose source is `source` (null: the package). */
export function parseRelationships(t: XmlTokens, source: PartName | null): RelationshipsResult {
  if (localName(tagName(t, t.root)) !== "Relationships" || namespaceOf(t, t.root) !== NAMESPACE)
    return { ok: false, detail: "the root element is not a relationships list" };
  const out: Relationship[] = [];
  const ids = new Set<string>();
  for (const i of childElements(t, t.root)) {
    if (namespaceOf(t, i) !== NAMESPACE || localName(tagName(t, i)) !== "Relationship") continue;
    const id = attribute(t, i, "Id");
    const type = attribute(t, i, "Type");
    const written = attribute(t, i, "Target");
    const external = attribute(t, i, "TargetMode") === "External";
    // Google Sheets writes one for each pivot table that says neither its name nor where it leads: nothing can use it.
    if (external && (id === undefined || written === undefined)) continue;
    if (id === undefined || type === undefined || written === undefined)
      return { ok: false, detail: "a Relationship without Id, Type or Target" };
    if (ids.has(id)) return { ok: false, detail: `relationship id ${id} appears twice` };
    ids.add(id);
    const target = external ? written.replace(/[\n\r]+/gu, "") : written;
    out.push({ id, type, target, external, part: external ? null : resolveTarget(source, target) });
  }
  return { ok: true, relationships: out };
}
