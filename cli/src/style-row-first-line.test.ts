// A look typed in styles.md is written in the save that writes the first line of its style: a header or footer the
// save makes, or a line in a built-in style the file does not define yet. Where no line has the style and none takes
// it, the look is written to the style all the same.
import { appendFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const inFolder = (file: string, name: string): string => join(`${file}.ao`, name);

/** `row` typed in styles.md above ao's list of the styles on no line, or above the file's properties. */
function typeRow(file: string, row: string): void {
  const path = inFolder(file, "styles.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => /^(?:Defined|File properties)/u.test(l));
  writeFileSync(path, [...lines.slice(0, at), row, ...lines.slice(at)].join("\n"));
}

/** A new file whose body is `lines`, unsaved, with `row` typed in styles.md. */
async function moths(lines: readonly string[], row: string): Promise<string> {
  const file = written("Moth nights.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of"))]);
  typeRow(file, row);
  return file;
}

const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

for (const which of ["header", "footer"])
  it(`a ${which} made in the save that types its style's look is in that look`, async () => {
    const style = which.replace(/^./u, (c) => c.toUpperCase());
    const file = await moths(["We counted at dusk."], `[${style}]    Calibri 8 · colour 7F7F7F`);
    appendFileSync(inFolder(file, "header-footer.md"), `[section 1 · ${which}] Moth nights\n`);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const xml = styleXml(file, style);
    expect(xml).toContain('<w:sz w:val="16"/>');
    expect(xml).toContain('<w:color w:val="7F7F7F"/>');
    // Word's own stops and spacing stay.
    expect(xml).toContain('<w:tab w:val="right" w:pos="9360"/>');
    expect(readFileSync(inFolder(file, "styles.md"), "utf8")).toMatch(
      new RegExp(`^\\[${style}\\] +Calibri 8 · colour 7F7F7F · 1 line$`, "mu"),
    );
  });

it("a look for a built-in style the file does not define is written with its first line", async () => {
  const file = await moths(
    ["#### By the hedge", "We counted at dusk."],
    "[Heading 4]  Calibri 13 bold · centered",
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const xml = styleXml(file, "Heading4");
  expect(xml).toContain('<w:sz w:val="26"/>');
  expect(xml).toContain('<w:jc w:val="center"/>');
  // Word's Heading 4 is italic, and the line typed is not.
  expect(xml).toContain('<w:i w:val="0"/>');
});

it("a look for a header the file has not got is written, and the header a later save makes is in it", async () => {
  const file = await moths(["We counted at dusk."], "[Header]    Calibri 8");
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(0);
  expect(first.text).toContain('note: style "Header": ');
  expect(first.text).toContain("no line has this style, so its look shows once one takes it");
  expect(styleXml(file, "Header")).toContain('<w:sz w:val="16"/>');
  expect(styleXml(file, "Header")).toContain('<w:tab w:val="right" w:pos="9360"/>');
  appendFileSync(inFolder(file, "header-footer.md"), "[section 1 · header] Moth nights\n");
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(styleXml(file, "Header")).toContain('<w:sz w:val="16"/>');
});

it("a look for Header where the file's header is in another style is written, and the save says where the header's own goes", async () => {
  const words = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const section =
    '<w:sectPr><w:headerReference w:type="default" r:id="rId21"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
  const file = wordFileWithParts("Moth nights.docx", `${words("We counted at dusk.")}${section}`, [
    { id: "rId21", file: "header1.xml", kind: "header", blocks: words("Moth nights") },
  ]);
  await runAo(["open", file], {});
  typeRow(file, "[Header]    Calibri 9");
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(0);
  expect(styleXml(file, "Header")).toContain('<w:sz w:val="18"/>');
  expect(first.text).toContain(
    "the file's header is in another style, so its look is changed in the [ ] of its own line in header-footer.md",
  );
  const line = "[section 1 · header · 9 pt]";
  const header = inFolder(file, "header-footer.md");
  writeFileSync(header, readFileSync(header, "utf8").replace("[section 1 · header]", line));
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(mainXml(file, "/word/header1.xml")).toContain('<w:sz w:val="18"/>');
});

it("a look for the style of a list's new items is written in the save that writes them", async () => {
  const file = await moths(["- Trim the lamp", "- Fold the sheet"], "[List Bullet]  Calibri 10");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(styleXml(file, "ListBullet")).toContain('<w:sz w:val="20"/>');
});
