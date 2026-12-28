// The data that a form's fields are tied to, brought beside their words: Word puts what the data holds into every field
// as it opens a file, so that words alone would be gone again.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { formFields, heldFor, textIn, type FormField } from "../fields/find.ts";
import { emptyPropertyPart, NEW_PROPERTY_PART, partXml, registryEdits, replaceParts } from "../opc/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";

interface Versions {
  readonly base: OpenDocument;
  readonly theirs: OpenDocument;
  readonly now: OpenDocument;
}
/** `doc`, made of the three, with what `theirs` put into the data of a field whose words are its own there. `all`: of any other too. */
export function withData({ base, theirs, now }: Versions, doc: OpenDocument, all: boolean): OpenDocument {
  const [b, t, n] = [base, theirs, now].map((d) => new Map(formFields(d).map((f) => [f.key, f] as const))) as [Map<string, FormField>, Map<string, FormField>, Map<string, FormField>];
  const splices = new Map<PartName, Map<string, readonly XmlSplice[]>>();
  for (const f of formFields(doc)) {
    const [before, after] = [b.get(f.key), t.get(f.key)];
    const [was, own] = [before?.tie?.held, n.get(f.key)?.tie?.held];
    // A program can lose the way to the data, and has the words alone.
    const is = after?.tie?.held ?? (after !== undefined && before !== undefined && textIn(after) !== textIn(before) ? heldFor(f, textIn(after), after.day ?? undefined) : undefined);
    if (f.tie === null || was === undefined || is === undefined || before === undefined || after === undefined || was === is || is === f.tie.held) continue;
    const isTheirs = textIn(before) === textIn(after) ? all && own === was : textIn(f) === textIn(after);
    if (!isTheirs) continue;
    const some = splices.get(f.tie.part) ?? new Map<string, readonly XmlSplice[]>();
    splices.set(f.tie.part, some.set(f.tie.key, f.tie.splices(is)));
  }
  const edits = [...splices].flatMap(([part, some]) => {
    const [read, made] = [partXml(doc, part), NEW_PROPERTY_PART[part]];
    // A file that never had a title has no part for it.
    const text = read === undefined ? emptyPropertyPart(part)?.source : read.ok ? read.xml.text : undefined;
    if (text === undefined) return [];
    const listed = read !== undefined || made === undefined ? [] : registryEdits(doc, [{ source: null, fresh: [{ name: part, rel: made.rel, type: made.type }] }]).edits;
    return [{ part, text: spliceXml(text, [...some.values()].flat().sort((x, y) => x.from - y.from)) }, ...listed];
  });
  const r = edits.length === 0 ? null : replaceParts(doc, edits);
  return r?.ok === true ? r.doc : doc;
}
