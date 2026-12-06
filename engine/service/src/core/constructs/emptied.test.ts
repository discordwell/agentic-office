// A link or a control that a decision empties is gone: decideRevisions removes a w:hyperlink or a
// run-level w:sdt whose only content the decision removed, and keeps one that still holds words.
import { describe, expect, it } from "vitest";
import type { DocState } from "@agentic-office/contracts";
import { partText, textsOf } from "../comments/stories.fixture.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { openTemplate, p, r } from "./template.fixture.ts";

const REV = 'w:author="Priya Raman" w:date="2026-11-02T10:31:00Z"';
const ins = (id: number, text: string): string => `<w:ins w:id="${id}" ${REV}>${r(text)}</w:ins>`;
const del = (id: number, text: string): string =>
  `<w:del w:id="${id}" ${REV}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const link = (inner: string): string => `<w:hyperlink r:id="rLink">${inner}</w:hyperlink>`;
const sdt = (inner: string): string =>
  `<w:sdt><w:sdtPr><w:tag w:val="cite"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

function decide(base: DocState, choice: "accept" | "reject"): DocState {
  const keys = revisionsOf(base.doc).entries.map((e) => e.key);
  const d = decideRevisions(base, keys, choice);
  if (!d.ok) throw new Error(`decide refused ${d.key}`);
  return d.state;
}
const main = (s: DocState): string => partText(s, "word/document.xml") ?? "";
const body = (s: DocState): string[] => textsOf(s, "body").map((b) => b.text);

describe("a decision that empties a link or a control", () => {
  const cases: [string, string, "accept" | "reject", RegExp, string][] = [
    [
      "a rejected insertion that is a link's only text",
      link(ins(9, "the portal")),
      "reject",
      /w:hyperlink/u,
      "See  now.",
    ],
    [
      "an accepted deletion that is a link's only text",
      link(del(9, "the portal")),
      "accept",
      /w:hyperlink/u,
      "See  now.",
    ],
    [
      "a rejected insertion that is a control's only text",
      sdt(ins(9, "Class A")),
      "reject",
      /w:sdt\b/u,
      "See  now.",
    ],
  ];
  for (const [name, inner, choice, gone, text] of cases)
    it(`removes it for ${name}`, () => {
      const base = openTemplate({ body: p(r("See "), inner, r(" now.")) });
      expect(main(base)).toMatch(gone);
      const after = decide(base, choice);
      expect(main(after)).not.toMatch(gone);
      expect(body(after)).toEqual([text]);
    });

  it("keeps a link that still holds words after the decision", () => {
    const base = openTemplate({
      body: p(r("See "), link(r("the ") + ins(9, "new portal")), r(".")),
    });
    const after = decide(base, "reject");
    expect(main(after)).toMatch(
      /<w:hyperlink r:id="rLink"><w:r><w:t xml:space="preserve">the <\/w:t><\/w:r><\/w:hyperlink>/u,
    );
    expect(body(after)).toEqual(["See the ."]);
  });
});
