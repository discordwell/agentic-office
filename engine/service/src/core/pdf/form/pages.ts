// Which page each widget sits on (ISO 32000-2 12.5.2): the page whose /Annots lists it, else the page its /P names,
// which some writers set without listing the widget. A widget on neither is on no page, and no viewer shows it.
import type { ObjRef } from "@agentic-office/types";
import { refOf, type ObjectDoc } from "../objects/index.ts";
import { annotsOf } from "../read/notes.ts";
import { resolve, type PageNode } from "../read/index.ts";

export function widgetPages(
  doc: ObjectDoc,
  nodes: readonly PageNode[],
  widgets: readonly ObjRef[],
): Map<ObjRef, number> {
  const out = new Map<ObjRef, number>();
  for (const a of annotsOf(doc, nodes)) if (!out.has(a.ref)) out.set(a.ref, a.page);
  const byRef = new Map(nodes.map((n, i) => [n.ref, i]));
  for (const w of widgets) {
    if (out.has(w)) continue;
    const p = resolve(doc, { t: "ref", v: w });
    const page = p?.t === "dict" ? byRef.get(refOf(p.v.get("P")) ?? ("" as ObjRef)) : undefined;
    if (page !== undefined) out.set(w, page);
  }
  return out;
}
