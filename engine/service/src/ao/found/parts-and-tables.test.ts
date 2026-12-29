// What ao check says of a file's parts and of a Word file's tables, with a file that shows each fault and one that does not.
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "../../core/index.ts";
import { bookBytes } from "../../core/sml/fixtures/book.fixture.ts";
import { docx } from "../../core/wml/docx.fixture.ts";
import { faultSaid } from "./fault.ts";
import { opensWhole, unreadXml } from "./opens.ts";
import { tableFaults } from "./word-tables.ts";

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const rewritten = (bytes: Uint8Array, part: string, edit: (xml: string) => string): Uint8Array => {
  const files = unzipSync(bytes);
  return zipSync({ ...files, [part]: strToU8(edit(strFromU8(files[part] ?? new Uint8Array()))) });
};
const docOf = (bytes: Uint8Array, kind: "wordprocessing" | "spreadsheet" = "wordprocessing") => {
  const r = openPackage(bytes, DEFAULT_LIMITS, [kind]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
};
const PLAIN = docx({ body: para("The kiln is lit at six."), comments: `<w:comment w:id="1" w:author="Ash">${para("Which kiln?")}</w:comment>` });

const STOPS: readonly (readonly [what: string, bytes: Uint8Array, why: string])[] = [
  ["a part named and not there", rewritten(PLAIN, "word/_rels/document.xml.rels", (x) => x.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/kiln.png"/></Relationships>')), "/word/document.xml names /word/media/kiln.png, which is not in the file"],
  ["a field never closed", docx({ body: '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r></w:p>' }), "a field (/word/document.xml) is opened and never closed"],
  ["two comments of one id", rewritten(PLAIN, "word/comments.xml", (x) => x.replace(/<w:comment .*<\/w:comment>/u, "$&$&")), "two comments have the id 1"],
  ["a part with no type", rewritten(PLAIN, "[Content_Types].xml", (x) => x.replace(/<Default Extension="xml"[^>]*>/u, "").replace(/<Override PartName="\/word\/comments\.xml"[^>]*>/u, "")), "[Content_Types].xml gives /word/comments.xml no type"],
];

test("what Word may stop at as it opens a file is said with its part", () => {
  for (const [what, bytes, why] of STOPS) expect([what, opensWhole(docOf(bytes), "Word").map(faultSaid)]).toEqual([what, [`the file: Word may ask to repair it or drop a part: ${why}. Mend that part.`]]);
});

test("a file whose parts are all there and read is passed over, and one with a part whose XML breaks off is told where", () => {
  expect([unreadXml(docOf(PLAIN)), opensWhole(docOf(PLAIN), "Word")]).toEqual([null, []]);
  const book = bookBytes({ sheets: [{ name: "Firings", body: "<sheetData/>" }] });
  expect(unreadXml(docOf(rewritten(book, "xl/worksheets/sheet1.xml", (x) => x.replace("</worksheet>", "")), "spreadsheet"))).toMatch(/^\/xl\/worksheets\/sheet1\.xml: .*not closed/u);
});

const A4 = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>';
const table = (widths: readonly number[], ...rows: readonly (readonly string[])[]): Uint8Array =>
  docx({
    body: `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((t, k) => `<w:tc><w:tcPr><w:tcW w:w="${widths[k] ?? 0}" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>${A4}`,
  });
const GLAZES = [["Glaze", "Temperature", "Notes"], ["Celadon", "1280", "reduction"]] as const;

const TABLES: readonly (readonly [what: string, wrong: Uint8Array, seen: string])[] = [
  ["a table that runs off its page", table([5000, 5000, 5000], ...GLAZES), "it is 750 pt wide where the page's text is 451 pt, so its last column runs off the page. Set its columns to 150, 150, 150 pt, which fits the page."],
  ["a column too narrow for a word", table([2000, 500, 2000], ...GLAZES), 'its column 2, 25 pt wide, is narrower than "Temperature", which Word breaks into "Te" and "mperature"; so too "1280" in column 2. Set its columns to 81, 63, 81 pt, which keeps every word whole.'],
];

test("a table that runs off its page or breaks a word is said with widths that mend it, and not again where it stood so before", () => {
  const right = table([3000, 3000, 3000], ...GLAZES);
  expect(tableFaults(right, null)).toEqual([]);
  for (const [what, wrong, seen] of TABLES) {
    const line = [`the table "Glaze | Temperature | Notes": ${seen}`];
    expect([what, tableFaults(wrong, null).map(faultSaid), tableFaults(wrong, wrong), tableFaults(wrong, right).map(faultSaid)]).toEqual([what, line, [], line]);
  }
});
