// Which pages the edits of a call can change, told by the file's objects alone, so that no other page is read: those of
// the fields and marks they name, and of the fields that the form works out from others.
import { dictOf, type ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { annotsOf, at, pageTree, terminalFields } from "@agentic-office/service/core/pdf/read";
import { fieldName, markName } from "./lines.ts";
import type { Read } from "./open.ts";

type Raw = Readonly<Record<string, unknown>>;

/** From 0; undefined where any page may be one of them. */
export function pagesTouched(doc: ObjectDoc, edits: readonly unknown[], from: ReadonlyMap<number, Read>): ReadonlySet<number> | undefined {
  const out = new Set<number>();
  const pageOf = new Map(annotsOf(doc, pageTree(doc)).map((a) => [a.ref, a.page] as const));
  const fields = terminalFields(doc);
  const add = (widgets: readonly (typeof fields)[number]["ref"][]): void => {
    for (const w of widgets) out.add(pageOf.get(w) ?? 0);
  };
  const lines = new Map([...pageOf].map(([ref, page]) => [markName(ref), page] as const));
  for (const f of fields) if (dictOf(at(doc, at(doc, { t: "ref", v: f.ref }, "AA"), "C")) !== null) add(f.widgets);
  // A mark put back stands on the page it had, which is found by its object's number, and else by its place.
  const pages = new Map(pageTree(doc).map((p, i) => [p.key, i] as const));
  for (const [k, { model }] of from) {
    const mark = model.notes.find((n) => markName(n.ref) === (edits[k] as Raw)["back"]);
    if (mark !== undefined) out.add(pages.get(mark.page) ?? model.pages.findIndex((p) => p.key === mark.page));
  }
  for (const edit of edits) {
    if (typeof edit !== "object" || edit === null) continue;
    const e = edit as Raw;
    if (typeof e["page"] === "number") out.add(e["page"] - 1);
    const line = e["line"] ?? e["remove"] ?? e["answer"] ?? e["after"] ?? e["back"];
    const named = fields.filter((f) => f.fullName === e["field"] || fieldName(f) === line);
    for (const f of named) add(f.widgets);
    const page = typeof line === "string" ? (lines.get(line) ?? /^p(\d+)/u.exec(line)?.[1]) : undefined;
    if (page !== undefined) out.add(typeof page === "number" ? page : Number(page) - 1);
  }
  return out;
}
