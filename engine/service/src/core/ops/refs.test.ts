// Cross-references keep up with the numbers: a REF field that showed a numbered paragraph's number shows its new one
// after a write that renumbered it, as a tracked change of its result where changes are tracked, and a table of
// contents is named as left as it was.
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { r } from "../wml/docx.fixture.ts";
import { apply, open, reopen, texts } from "./ops.fixture.ts";

const NUMBERING =
  '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
const clause = (text: string, mark = ""): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${mark}${r(text)}</w:p>`;
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const ref = (shown: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref2 \\r \\h </w:instrText></w:r>${fld("separate")}${r(shown)}${fld("end")}`;
const toc = `<w:p>${fld("begin")}<w:r><w:instrText> TOC \\o </w:instrText></w:r>${fld("separate")}${r("1 Scope")}${fld("end")}</w:p>`;

const contract = () =>
  open({
    numbering: NUMBERING,
    body: [
      toc,
      clause("Scope"),
      clause("Payment", '<w:bookmarkStart w:id="9" w:name="_Ref2"/><w:bookmarkEnd w:id="9"/>'),
      `<w:p>${r("Pay as clause ")}${ref("2")}${r(" says.")}</w:p>`,
    ].join(""),
  });

/** A clause put in after Scope, in this mode. */
function inserted(mode: "tracked" | "direct") {
  const base = contract();
  const scope = texts(base).find((b) => b.text === "Scope")?.anchor;
  if (scope === undefined) throw new Error("no clause");
  const out = apply(
    base,
    [{ op: "insert_blocks", where: "after", anchor: scope, blocks: [{ text: "Modern slavery" }] }],
    mode,
  );
  if (!out.ok) throw new Error(JSON.stringify(out.reason));
  return { base, out, after: reopen(out.next) };
}
const payLine = (state: Parameters<typeof texts>[0]): string | undefined =>
  texts(state).find((b) => b.text.startsWith("Pay as clause"))?.text;

describe.each(["tracked", "direct"] as const)("cross-references, %s", (mode) => {
  test("a REF to a clause shows its new number after a clause goes in before it", () => {
    const { base, out, after } = inserted(mode);
    expect(payLine(after)).toBe('Pay as clause ⟦field REF: "3"⟧ says.');
    expect(texts(after).find((b) => b.text === "Payment")?.list?.label).toBe("3");
    expect(verifyEffect(base, after, out.effect)).toEqual([]);
    expect(out.notes).toContainEqual({ note: "fields_left", fields: ["the table of contents"] });
  });
});

test("a tracked REF's new number goes back when the write is rejected", () => {
  const { out, after } = inserted("tracked");
  expect(payLine(rejectRevisions(after, out.effect.revisions))).toBe(
    'Pay as clause ⟦field REF: "2"⟧ says.',
  );
});
