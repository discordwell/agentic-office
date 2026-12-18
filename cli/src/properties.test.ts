// A file's own properties that name a work, a person or an organisation (title, author, last editor, company, subject,
// manager): styles.md's last line shows them, and new words between its quotes, none to clear one, are written where
// Word reads them, in core.xml and app.xml.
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
  it("are named in the guide as styles.md's to edit, and styles.md says how on its first line", async () => {
    const file = wordFile("Report.docx", "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>", undefined, "Old title");
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const also = readFileSync(join(`${file}.ao`, "README.md"), "utf8")
      .split("\n")
      .find((l) => l.startsWith("Edit also: "));
    expect(also).toMatch(/styles\.md, [^·]*file properties/u);
    expect(stylesOf(file).split("\n")[0]).toContain(
      "the last line is the file's properties: change the words in its quotes, or empty them",
    );
  });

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

  it("shows the subject and the manager with the others that name people, and a save clears or sets each", async () => {
    const file = wordFile(
      "Pond survey.docx",
      "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>",
      undefined,
      "Pond survey",
      {
        subject: "Newt counts at Fallow Mere",
        author: "R. Quill",
        lastModifiedBy: "T. Marsh",
        manager: "H. Wren",
        company: "Fallow Mere Trust",
      },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const was = stylesOf(file);
    const line = was.split("\n").find((l) => l.startsWith("File properties: ")) ?? "";
    for (const shown of [
      'title "Pond survey"',
      'subject "Newt counts at Fallow Mere"',
      'author "R. Quill"',
      'last modified by "T. Marsh"',
      'manager "H. Wren"',
      'company "Fallow Mere Trust"',
    ])
      expect(line).toContain(shown);
    // A template made from it keeps no one's name: each is cleared, and the subject set anew.
    const now = line
      .replace('"Newt counts at Fallow Mere"', '"Newt counts"')
      .replace('"R. Quill"', '""')
      .replace('"T. Marsh"', '""')
      .replace('"H. Wren"', '""')
      .replace('"Fallow Mere Trust"', '""');
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    writeFileSync(path, was.replace(line, now));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const core = mainXml(file, "/docProps/core.xml");
    expect(core).toContain("<dc:subject>Newt counts</dc:subject>");
    for (const gone of ["R. Quill", "T. Marsh"]) expect(core).not.toContain(gone);
    const app = mainXml(file, "/docProps/app.xml");
    for (const gone of ["H. Wren", "Fallow Mere Trust"]) expect(app).not.toContain(gone);
    const copy = copied(file, "copy.docx");
    await runAo(["open", copy], {});
    expect(
      stylesOf(copy)
        .split("\n")
        .find((l) => l.startsWith("File properties: ")),
    ).toBe(now);
  });

  it("writes a manager into a file whose properties name none", async () => {
    const file = wordFile(
      "Rota.docx",
      "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>",
      undefined,
      "Rota",
      {
        company: "Fallow Mere Trust",
      },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const was = stylesOf(file);
    const line = was.split("\n").find((l) => l.startsWith("File properties: ")) ?? "";
    expect(line).toContain('manager ""');
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    writeFileSync(path, was.replace(line, line.replace('manager ""', 'manager "A. Heron"')));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file, "/docProps/app.xml")).toContain("<Manager>A. Heron</Manager>");
  });

  it("shows a new file's properties empty, and a save makes the parts that keep them", async () => {
    const other = wordFile("Other.docx", "<w:p><w:r><w:t>Body.</w:t></w:r></w:p>");
    const file = join(dirname(other), "Handout.docx");
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const was = stylesOf(file);
    const line = was.split("\n").find((l) => l.startsWith("File properties: "));
    expect(line).toBe(
      'File properties: title "" · author "" · last modified by "" · company "" · subject "" · manager "" · language "en-US"',
    );
    const path = join(`${file}.ao`, "styles.md");
    chmodSync(path, 0o644);
    const now = (line ?? "")
      .replace('title ""', 'title "Staff handout"')
      .replace('company ""', 'company "Kestrelton"');
    writeFileSync(path, was.replace(line ?? "", now));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(mainXml(file, "/docProps/core.xml")).toContain("<dc:title>Staff handout</dc:title>");
    expect(mainXml(file, "/docProps/app.xml")).toContain("<Company>Kestrelton</Company>");
  });
});
