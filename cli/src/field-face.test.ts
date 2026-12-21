// A size and colour written over a line's words reach the fields among them: every run of each field, its begin,
// instruction, separator, result and end, takes the face, as Word gives a field the look of the words around it. A
// field whose runs show another face than its line's is shown with that face, so the folder says what the file holds.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const LOOK = '<w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>';
const footerOf = (file: string): string => readFileSync(`${file}.ao/header-footer.md`, "utf8");

it("gives every run of a line's fields the size and colour written over the line", async () => {
  const file = written("Hive tally.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const footer = "[section 1 · footer]\nSheet ⟦field PAGE⟧ of ⟦field NUMPAGES⟧\n";
  writeFileSync(`${file}.ao/header-footer.md`, footer);
  editBody(file, (ls) => ["Frames were checked.", ...ls.filter((l) => l.includes("⟦end of"))]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const line = footerOf(file).trimEnd();
  const faced = line.replace(/\] (Sheet .*)$/u, "] [$1]{Calibri 8 pt · colour 7F7F7F}");
  writeFileSync(`${file}.ao/header-footer.md`, `${faced}\n`);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  const p = /<w:p>[\s\S]*?<\/w:p>/u.exec(mainXml(file, "/word/footer1.xml"))?.[0] ?? "";
  const runs = [...p.matchAll(/<w:r>([\s\S]*?)<\/w:r>/gu)].map(([, r]) => r ?? "");
  expect(runs.filter((r) => r.includes("w:fldChar") || r.includes("w:instrText")).length).toBe(8);
  expect(runs.filter((r) => !r.startsWith(LOOK))).toEqual([]);
  expect(footerOf(file)).toContain("· footer · Calibri 8 pt · colour 7F7F7F] Sheet ⟦field PAGE");
});

for (const track of [false, true])
  it(`gives a new footer line's fields the face its one span writes over the line${track ? ", tracked" : ""}`, async () => {
    const file = written("Hive tally.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (ls) => ["Frames were checked.", ...ls.filter((l) => l.includes("⟦end of"))]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    writeFileSync(
      `${file}.ao/header-footer.md`,
      "[section 1 · footer] [Sheet ⟦field PAGE⟧ of ⟦field NUMPAGES⟧]{Calibri 8 pt · colour 7F7F7F}\n",
    );
    const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
    expect(out.exit, out.text).toBe(0);
    const p = /<w:p>[\s\S]*?<\/w:p>/u.exec(mainXml(file, "/word/footer1.xml"))?.[0] ?? "";
    const runs = [...p.matchAll(/<w:r>([\s\S]*?)<\/w:r>/gu)].map(([, r]) => r ?? "");
    expect(runs.filter((r) => /w:fldChar|w:instrText/u.test(r)).length).toBe(8);
    expect(runs.filter((r) => !/<w:sz w:val="16"\/>/u.test(r) || !/w:val="7F7F7F"/u.test(r))).toEqual(
      [],
    );
    expect(footerOf(file)).toContain("· footer · Calibri 8 pt · colour 7F7F7F] Sheet ⟦field PAGE");
    expect(out.text).not.toMatch(/did not write/u);
  });

/** A footer paragraph whose words are 8 pt grey and whose PAGE field's runs have no face of their own. */
const FOOTER = [
  `<w:p><w:r>${LOOK}<w:t xml:space="preserve">Sheet </w:t></w:r>`,
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>',
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r>',
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
  `<w:r>${LOOK}<w:t xml:space="preserve"> in the hive book</w:t></w:r></w:p>`,
].join("");

it("shows a field whose runs keep their style's face apart from its line's face", async () => {
  const body = [
    "<w:p><w:r><w:t>Frames were checked.</w:t></w:r></w:p>",
    '<w:sectPr><w:footerReference w:type="default" r:id="rIdF1"/></w:sectPr>',
  ].join("");
  const file = wordFileWithParts("Hive book.docx", body, [
    { id: "rIdF1", file: "footer1.xml", kind: "footer", blocks: FOOTER },
  ]);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(footerOf(file)).toMatch(
    /· colour 7F7F7F\] Sheet \[⟦field PAGE: "2"⟧\]\{[^}]*11 pt[^}]*\} in the hive book/u,
  );
});
