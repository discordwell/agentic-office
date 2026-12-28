// The data that fields are tied to, kept in step with a decision of tracked changes as Word keeps it: a rejection gives
// a field its old words back, and data left with the new ones would put those in again as Word opens the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { dateOf } from "../constructs/date.ts";
import { partXml, replaceParts } from "../opc/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";
import { formFields, heldFor, shownFrom, textIn, WRITTEN, type FormField } from "./find.ts";

/** What the data would hold for what a field reads. */
function heldBy(f: FormField): string {
  const text = textIn(f);
  const day = f.kind === "date" && typeof text === "string" ? dateOf(text, { format: f.pattern ?? "", lid: f.lid })?.full.slice(0, 10) : undefined;
  return heldFor(f, text, day);
}

/** `after`, what a decision made of `before`, with the data of each field whose words it changed, where all tied to that read alike. */
export function dataDecided(before: OpenDocument, after: OpenDocument): { readonly doc: OpenDocument; readonly parts: readonly PartName[] } {
  const tied = formFields(after).filter((f) => f.tie !== null && WRITTEN.has(f.shut));
  if (tied.length === 0) return { doc: after, parts: [] };
  const was = new Map(formFields(before).map((f) => [f.key, textIn(f)] as const));
  const splices = new Map<PartName, XmlSplice[]>();
  for (const all of Map.groupBy(tied, (f) => f.tie?.key ?? "").values()) {
    const [first] = all;
    if (first === undefined || first.tie === null || all.every((f) => was.get(f.key) === textIn(f))) continue;
    const held = heldBy(first);
    if (held === first.tie.held || !all.every((f) => shownFrom(f, held).value === textIn(f))) continue;
    splices.set(first.tie.part, [...(splices.get(first.tie.part) ?? []), first.tie.splice(held)]);
  }
  const edits = [...splices].flatMap(([part, some]) => {
    const read = partXml(after, part);
    return read?.ok === true ? [{ part, text: spliceXml(read.xml.text, some) }] : [];
  });
  const r = edits.length === 0 ? null : replaceParts(after, edits);
  return r?.ok === true ? { doc: r.doc, parts: edits.map((e) => e.part) } : { doc: after, parts: [] };
}
