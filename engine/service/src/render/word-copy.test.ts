// The copy of a Word file that LibreOffice is given to draw, made so that it draws what Word shows.
import { expect, it } from "vitest";
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, packagePart } from "../core/opc/index.ts";
import { docx } from "../core/wml/docx.fixture.ts";
import { drawnWord } from "./word-copy.ts";

/** The text of a file of this body as LibreOffice is given it, and whether it is the file's own. */
function given(body: string): { readonly xml: string; readonly same: boolean } {
  const r = openPackage(docx({ body }), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  const now = drawnWord(r.doc);
  return { xml: packagePart(now, mainDocumentPart(now))?.xml?.text ?? "", same: now === r.doc };
}
const run = (text: string): string => `<w:r><w:t>${text}</w:t></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (code: string, shown: string): string => `${mark("begin")}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark("separate")}${run(shown)}${mark("end")}`;
const cells = (...widths: readonly number[]): string => `<w:tr>${widths.map((w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p>${run("Oars")}</w:p></w:tc>`).join("")}</w:tr>`;
const table = (grid: readonly number[], row: string, props = ""): string => `<w:tbl><w:tblPr>${props}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${row}</w:tbl>`;
const TEXT = `<w:p>${run("Oars.")}</w:p>`;

it("the number of a chapter in a caption stands as the file shows it, and a field that LibreOffice draws right stays", () => {
  const caption = `<w:p>${run("Figure ")}${field("STYLEREF 1 \\s", "2")}${run("-")}${field("SEQ Figure \\* ARABIC \\s 1", "1")}</w:p><w:p>${field("SEQ Table \\* ARABIC", "4")}${field('STYLEREF "Heading 1"', "Boats")}</w:p>`;
  expect([...given(caption).xml.matchAll(/<w:instrText[^>]*>\s*([^<]*?)\s*</gu)].map((m) => m[1])).toEqual(["ADDIN ao", "ADDIN ao", "SEQ Table \\* ARABIC", 'STYLEREF "Heading 1"']);
});

it("a table whose cells alone have widths gets columns as wide, and two of other widths or places right under each other are parted", () => {
  const grids = (body: string): string[] => [...given(body).xml.matchAll(/<w:tblGrid>(.*?)<\/w:tblGrid>/gsu)].map((m) => [...(m[1] ?? "").matchAll(/w:w="(\d+)"/gu)].map((w) => w[1]).join(" "));
  expect(grids([table([3000, 3000], cells(1200, 4800)), TEXT, table([2000, 4000], cells(1200, 4800)), TEXT, table([3000, 3000], cells(3000, 3000))].join(""))).toEqual(["1200 4800", "2000 4000", "3000 3000"]);
  const [wide, narrow, right] = [table([1200, 4800], cells(1200, 4800)), table([1000, 1200], cells(1000, 1200)), table([1000, 1200], cells(1000, 1200), '<w:jc w:val="right"/>')];
  const parted = (body: string): number => given(body).xml.split('w:line="20" w:lineRule="exact"').length - 1;
  expect([parted(wide + narrow + TEXT + narrow + right), parted(narrow + narrow + TEXT + wide)]).toEqual([2, 0]);
  expect(given(TEXT).same).toBe(true);
});
