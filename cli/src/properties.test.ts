// A file's own properties (title, author, last editor, company): styles.md's last line shows them, and new words
// between its quotes are written where Word reads them, in core.xml and app.xml.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const stylesOf = (file: string): string => readFileSync(join(`${file}.ao`, "styles.md"), "utf8");
const propsLine = (text: string): string | undefined =>
  text.split("\n").find((l) => l.includes('"A. Writer"'));

describe("the file's properties", () => {
  it("shows the title, author, last editor and company, and a save writes the new ones", async () => {
    const file = wordFile(
      "Report.docx",
      "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>",
      undefined,
      "Old title",
      { author: "A. Writer", company: "Old Co" },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const was = stylesOf(file);
    const line = propsLine(was);
    expect(line).toBeDefined();
    expect(line).toContain('"Old title"');
    expect(line).toContain('"Old Co"');
    const now = (line ?? "")
      .replace('"Old title"', '"Q3 review"')
      .replace('""', '"B. Editor"')
      .replace('"Old Co"', '"New Co"');
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    writeFileSync(path, was.replace(line ?? "", now));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not written|Not saved/u);
    expect(saved.exit).toBe(0);
    const core = mainXml(file, "/docProps/core.xml");
    expect(core).toContain("<dc:title>Q3 review</dc:title>");
    expect(core).toContain("<dc:creator>A. Writer</dc:creator>");
    expect(core).toContain("<cp:lastModifiedBy>B. Editor</cp:lastModifiedBy>");
    expect(mainXml(file, "/docProps/app.xml")).toContain("<Company>New Co</Company>");
    const copy = copied(file, "copy.docx");
    await runAo(["open", copy], {});
    expect(propsLine(stylesOf(copy))).toBe(now);
  });

  it("shows a new file's properties empty, and a save makes the parts that keep them", async () => {
    const other = wordFile("Other.docx", "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>");
    const file = join(dirname(other), "Handout.docx");
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const was = stylesOf(file);
    const line = was.split("\n").find((l) => l.startsWith("File properties: "));
    expect(line).toBe(
      'File properties: title "" · author "" · last modified by "" · company "" · language "en-US"',
    );
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    const now = (line ?? "")
      .replace('title ""', 'title "Staff handout"')
      .replace('company ""', 'company "Northfield"');
    writeFileSync(path, was.replace(line ?? "", now));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file, "/docProps/core.xml")).toContain("<dc:title>Staff handout</dc:title>");
    expect(mainXml(file, "/docProps/app.xml")).toContain("<Company>Northfield</Company>");
  });
});
