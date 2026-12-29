import { expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, packagePart, replaceParts } from "../opc/index.ts";
import { docx } from "../wml/docx.fixture.ts";
import { viewOf } from "./view.ts";

const level = (k: number, text: string): string => `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/></w:lvl>`;
const numbering = `<w:abstractNum w:abstractNumId="1">${level(0, "%1.")}${level(1, "%1.%2")}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const p = (k: number, at?: number): string =>
  `<w:p>${at === undefined ? "" : `<w:pPr><w:numPr><w:ilvl w:val="${at}"/><w:numId w:val="1"/></w:numPr></w:pPr>`}<w:r><w:t>Clause ${k} stands.</w:t></w:r></w:p>`;

function opened(body: string): OpenDocument {
  const r = openPackage(docx({ body, numbering, styles }), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}
function written(doc: OpenDocument, was: string, now: string): OpenDocument {
  const part = mainDocumentPart(doc);
  const r = replaceParts(doc, [{ part, text: (packagePart(doc, part)?.xml?.text ?? "").replace(was, now) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}
/** What the body shows, and the items its lists count, in their order. */
const read = (doc: OpenDocument): unknown => {
  const body = viewOf(doc).stories.find((s) => s.scope === "body");
  return { total: body?.total, blocks: body?.blocks.map((b) => [b.path, b.ordinal, b.place, b.body]), counted: [...(body?.counted.values() ?? [])] };
};

// Items at both levels at its start, and more far on.
const items = new Map([[1, 0], [2, 1], [3, 0], [600, 0], [601, 1]]);
const body = (n: number): string => Array.from({ length: n }, (_, k) => p(k, items.get(k))).join("");
const BY = 'w:author="Ann Teal" w:date="2027-03-02T09:00:00Z"';
const before = `<w:p><w:pPr><w:rPr><w:ins w:id="91" ${BY}/></w:rPr></w:pPr><w:r><w:t>The last clause but one.</w:t></w:r></w:p>`;
const CASES: Readonly<Record<string, readonly [file: string, ...changes: readonly (readonly [was: string, now: string])[]]>> = {
  "an item at the start is none any more, then a change further on": [body(900), [p(2, 1), p(2)], ["Clause 100 stands.", "Clause 100 goes."]],
  // The moved paragraph is the first of the blocks that are read anew.
  "a paragraph moved to the end behind one whose break came with it": [`${body(255)}${before}<w:p><w:moveTo w:id="92" ${BY}><w:r><w:t>Moved here.</w:t></w:r></w:moveTo></w:p>`, ["Moved here.", "Moved to here."]],
  "two changes that stand far apart": [body(1200), ["Clause 5 stands.", "Clause 5 goes."], ["Clause 1100 stands.", "Clause 1100 goes."]],
};

it("the view of a long text after changes is that of the changed file read alone, and what no change touched is not read again", () => {
  for (const [what, [file, ...changes]] of Object.entries(CASES)) {
    const first = opened(file);
    const untouched = viewOf(first).stories[0]?.blocks[700];
    const last = changes.reduce((doc, [was, now]) => {
      const next = written(doc, was, now);
      viewOf(next);
      return next;
    }, first);
    expect([what, read(last)]).toEqual([what, read(opened(changes.reduce((xml, [was, now]) => xml.replace(was, now), file)))]);
    if (what.startsWith("two")) expect(viewOf(last).stories[0]?.blocks[700]).toBe(untouched);
  }
});
