import { describe, expect, it } from "vitest";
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

describe("the view of a long story after a change", () => {
  // Items at both levels at its start, and more far on.
  const items = new Map([[1, 0], [2, 1], [3, 0], [600, 0], [601, 1]]);
  const body = (n: number): string => Array.from({ length: n }, (_, k) => p(k, items.get(k))).join("");

  it("counts the items of its lists as a reading of the file alone does, once an item before them is none", () => {
    const first = opened(body(900));
    viewOf(first);
    const plain = written(first, p(2, 1), p(2));
    viewOf(plain);
    const last = written(plain, "Clause 100 stands.", "Clause 100 goes.");
    const alone = opened(body(900).replace(p(2, 1), p(2)).replace("Clause 100 stands.", "Clause 100 goes."));
    expect(read(last)).toEqual(read(alone));
  });

  it("keeps the break before a paragraph moved to the story's end with its move, where that paragraph is changed again", () => {
    const by = 'w:author="Ann Teal" w:date="2027-03-02T09:00:00Z"';
    const before = `<w:p><w:pPr><w:rPr><w:ins w:id="91" ${by}/></w:rPr></w:pPr><w:r><w:t>The last clause but one.</w:t></w:r></w:p>`;
    // The moved paragraph is the first of the blocks that are read anew.
    const file = `${body(255)}${before}<w:p><w:moveTo w:id="92" ${by}><w:r><w:t>Moved here.</w:t></w:r></w:moveTo></w:p>`;
    const first = opened(file);
    viewOf(first);
    expect(read(written(first, "Moved here.", "Moved to here."))).toEqual(read(opened(file.replace("Moved here.", "Moved to here."))));
  });

  it("is that of the file read alone where two changes stand far apart", () => {
    const first = opened(body(1200));
    viewOf(first);
    const [a, b] = ["Clause 5 stands.", "Clause 1100 stands."];
    const last = written(written(first, a, "Clause 5 goes."), b, "Clause 1100 goes.");
    const at = [first, last].map((doc) => viewOf(doc).stories[0]?.blocks[700]);
    expect(at[0]).toBe(at[1]);
    expect(read(last)).toEqual(read(opened(body(1200).replace(a, "Clause 5 goes.").replace(b, "Clause 1100 goes."))));
  });
});
