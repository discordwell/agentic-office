// A save that renumbers a list item a cross-reference names refreshes the reference, and the core notes the fields it
// leaves with old numbers. ao's save brings the table of contents to the headings after, or the guide says it leaves
// it as it is, so ao's receipt names only the other fields.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { fld, para, run, toc, withTocStyles } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("a renumbering save does not say the table of contents keeps the old numbers", async () => {
  const item = (text: string, mark = ""): string =>
    `<w:p><w:pPr><w:pStyle w:val="ListNumber"/></w:pPr>${mark}${run(text)}</w:p>`;
  const ref = `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref2 \\r \\h </w:instrText></w:r>${fld("separate")}${run("2")}${fld("end")}`;
  const file = withTocStyles(
    wordFile(
      "Contract.docx",
      [
        para("Contents"),
        toc([[1, "Terms", "1"]]),
        para("Terms", "Heading1"),
        item("Scope"),
        item("Payment", '<w:bookmarkStart w:id="9" w:name="_Ref2"/><w:bookmarkEnd w:id="9"/>'),
        `<w:p>${run("Pay as clause ")}${ref}${run(" says.")}</w:p>`,
      ].join(""),
    ),
  );
  await runAo(["open", file], {});
  editBody(file, (lines) => {
    const at = lines.findIndex((l) => l.includes("Scope"));
    return [...lines.slice(0, at + 1), "1. Modern slavery", ...lines.slice(at + 1)];
  });
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(bodyLines(file).some((l) => l.includes('⟦field REF: "3"⟧'))).toBe(true);
  expect(saved.text).not.toContain("the old stay in the table of contents");
});
