// The copy of a Word file that LibreOffice draws: a caption's chapter number, which LibreOffice draws as the heading's
// words, and a count begun anew in each chapter stand there as the file shows them, and a table whose cells alone have
// widths has columns as wide. A file with none of these is drawn as it is.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { libreOffice } from "./drawer.ts";
import { removeCopies } from "./testing/files.ts";
import { fld, begin, para, run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The main part of what LibreOffice is given to draw `file`. */
async function given(file: string): Promise<string> {
  let sent: Uint8Array | undefined;
  const drawer = libreOffice({
    send: (request) => {
      const [first] = request.form;
      sent = first !== undefined && "file" in first ? first.file.bytes : undefined;
      return Promise.resolve({ unreachable: true });
    },
  });
  await drawer.convert({ bytes: new Uint8Array(readFileSync(file)), name: file }, "pdf", 60_000);
  if (sent === undefined) throw new Error("nothing was given to draw");
  writeFileSync(file, sent);
  return mainXml(file);
}

const field = (code: string, shown: string): string => `${begin(` ${code} `)}${run(shown)}${fld("end")}`;
const codes = (xml: string): string[] => [...xml.matchAll(/<w:instrText[^>]*>\s*([^<]*?)\s*</gu)].map((m) => m[1] ?? "");
const cells = (...widths: readonly number[]): string =>
  `<w:tr>${widths.map((w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para("Oars")}</w:tc>`).join("")}</w:tr>`;
const table = (grid: readonly number[], ...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr/><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
const grids = (xml: string): string[] => [...xml.matchAll(/<w:tblGrid>(.*?)<\/w:tblGrid>/gsu)].map((m) => [...(m[1] ?? "").matchAll(/w:w="(\d+)"/gu)].map((w) => w[1]).join(" "));

it("keeps a caption's chapter numbers as the file shows them, and the fields LibreOffice draws right", async () => {
  const caption = `<w:p>${run("Figure ")}${field("STYLEREF 1 \\s", "2")}${run("-")}${field("SEQ Figure \\* ARABIC \\s 1", "1")}${run(": The slip")}</w:p>`;
  const others = `<w:p>${field("SEQ Table \\* ARABIC", "4")}${field("STYLEREF \"Heading 1\"", "Boats")}</w:p>`;
  expect(codes(await given(wordFile("Boats.docx", caption + others)))).toEqual(["ADDIN ao", "ADDIN ao", "SEQ Table \\* ARABIC", 'STYLEREF "Heading 1"']);
});

it("gives equal columns the widths that the cells ask for, and leaves other tables", async () => {
  const file = wordFile("Boats.docx", [table([3000, 3000], cells(1200, 4800)), table([2000, 4000], cells(1200, 4800)), table([3000, 3000], cells(3000, 3000))].join(""));
  expect(grids(await given(file))).toEqual(["1200 4800", "2000 4000", "3000 3000"]);
  const plain = wordFile("Plain.docx", para("Oars."));
  const was = readFileSync(plain);
  await given(plain);
  expect(readFileSync(plain).equals(was)).toBe(true);
});

it("parts two tables that stand right under each other where LibreOffice would give both the last one's width or place", async () => {
  const [wide, narrow] = [table([1200, 4800], cells(1200, 4800)), table([1000, 1200], cells(1000, 1200))];
  const right = narrow.replace("<w:tblPr/>", '<w:tblPr><w:jc w:val="right"/></w:tblPr>');
  const parted = async (body: string): Promise<number> => (await given(wordFile("Boats.docx", body))).split('w:line="20" w:lineRule="exact"').length - 1;
  expect(await parted(wide + narrow + para("Oars.") + narrow + right)).toBe(2);
  expect(await parted(narrow + narrow + para("Oars.") + wide)).toBe(0);
});
