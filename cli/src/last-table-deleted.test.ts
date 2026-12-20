// A body whose last block is a table, with no paragraph after it, keeps a paragraph when the table is deleted: Word's
// body ends with a paragraph before its section properties (ECMA-376 Part 1, 17.2.2), so the folder is laid out with
// its end line and every file it had, and a table written next is saved.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
/** A two-row table and nothing after it: the body's last block before its section properties. */
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row("Peg 1", "Twine")}${row("Peg 2", "Wicks")}</w:tbl>`;
const HEADER = "<w:p><w:r><w:t>Quarvy stores</w:t></w:r></w:p>";

/** The main part's body, from its opening tag. */
const body = (file: string): string => {
  const xml = mainXml(file);
  return xml.slice(xml.indexOf("<w:body>"));
};
/** The words of the body's runs, in order. */
const words = (file: string): string =>
  [...body(file).matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");

it("keeps a paragraph, the end line and the header when the table that ended the body is deleted", async () => {
  const file = wordFile("stores.docx", TABLE, HEADER);
  expect(body(file)).toMatch(/<\/w:tbl><w:sectPr/u);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const dir = `${file}.ao`;
  expect(readFileSync(join(dir, "body.md"), "utf8")).toContain("| Peg 2 | Wicks |");
  writeFileSync(join(dir, "body.md"), "");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(body(file)).not.toContain("<w:tbl>");
  expect(body(file)).toMatch(/<w:p[ />][\s\S]*<w:sectPr/u);
  expect(readFileSync(join(dir, "body.md"), "utf8")).toContain("⟦end of the document⟧");
  expect(existsSync(join(dir, "header-footer.md"))).toBe(true);
  expect(readFileSync(join(dir, "header-footer.md"), "utf8")).toContain("Quarvy stores");
});

it("writes a table into the body that deleting its only table left", async () => {
  const file = wordFile("stores.docx", TABLE, HEADER);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  writeFileSync(md, "");
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const end = readFileSync(md, "utf8").split("\n").find((l) => l.includes("⟦end of the document⟧")) ?? "";
  writeFileSync(md, `⟦table⟧\n| Peg 7 | Bellows |\n| Peg 8 | Tongs |\n${end}\n`);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("no change was needed");
  expect(words(file)).toBe("Peg 7 Bellows Peg 8 Tongs");
  expect(readFileSync(md, "utf8")).toContain("| Peg 8 | Tongs |");
});

it("tracks the table's deletion and the paragraph that then ends the body, the end line and the header kept", async () => {
  const file = wordFile("stores.docx", TABLE, HEADER);
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  const dir = `${file}.ao`;
  writeFileSync(join(dir, "body.md"), "");
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(body(file)).toMatch(/<w:trPr><w:del [^>]*\/><\/w:trPr>/u);
  expect(body(file)).toMatch(/<\/w:tbl><w:p><w:pPr><w:rPr><w:ins [^>]*\/><\/w:rPr><\/w:pPr><\/w:p><w:sectPr/u);
  expect(readFileSync(join(dir, "body.md"), "utf8")).toContain("⟦end of the document⟧");
  expect(readFileSync(join(dir, "header-footer.md"), "utf8")).toContain("Quarvy stores");
});
