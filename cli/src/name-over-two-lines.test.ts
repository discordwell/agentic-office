// A name that holds a line break in the file, as another tool can write one, stands on one line of the folder: a style's,
// a reviewer's, a font's, a bookmark's, a link's, a content control's and a file property's. A line elsewhere is
// saved, and the name in the file is as it was; what the line names can still be decided.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { turn } from "./testing/pond.ts";
import { link, linkedFile } from "./testing/word-links.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (words: string, look = ""): string =>
  `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${words}</w:t></w:r>`;
const para = (...inner: string[]): string => `<w:p>${inner.join("")}</w:p>`;
const LAST = para(run("The pear tree is old."));

const file = (name: string, inner: string, title?: string): string =>
  wordFile(name, `${inner}${LAST}`, undefined, title);
const dated = 'w:date="2025-03-04T09:15:00Z"';
const GATE = '<w:sdt><w:sdtPr><w:alias w:val="Gate&#10;name"/><w:tag w:val="gate&#10;tag"/></w:sdtPr>';

const FILES: readonly (readonly [string, () => string, string, string])[] = [
  [
    "a style",
    () => {
      const made = file("style.docx", para('<w:pPr><w:pStyle w:val="Pull"/></w:pPr>', run("Quoted words.")));
      withStyles(
        made,
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Pull"><w:name w:val="Pull&#10;quote"/><w:basedOn w:val="Normal"/></w:style>',
      );
      return made;
    },
    "[Pull quote] Quoted words.",
    '<w:name w:val="Pull&#10;quote"/>',
  ],
  [
    "a reviewer",
    () => file("reviewer.docx", para(run("Bring "), `<w:ins w:id="7" w:author="Mabyn&#10;Lusk" ${dated}>${run("gloves")}</w:ins>`)),
    '↳ pending insertion by Mabyn Lusk, 2025-03-04: "gloves"',
    'w:author="Mabyn&#10;Lusk"',
  ],
  [
    "a font",
    () => file("font.docx", para(run("Wide words.", '<w:rFonts w:ascii="Loud&#10;Face" w:hAnsi="Loud&#10;Face"/>'))),
    "Loud Face",
    'w:ascii="Loud&#10;Face"',
  ],
  [
    "a bookmark a link goes to",
    () => file("link.docx", para(`<w:hyperlink w:anchor="Gate&#10;one">${run("the gate")}</w:hyperlink>`)),
    "[the gate](<#Gate one>)",
    'w:anchor="Gate&#10;one"',
  ],
  [
    "an address a link goes to",
    () => linkedFile("address.docx", `${para(link("rIdOut", "the gate"))}${LAST}`, { rIdOut: "https://skelby.example/ga&#10;te" }),
    "[the gate](https://skelby.example/gate)",
    'r:id="rIdOut"',
  ],
  [
    "a content control",
    () => file("control.docx", `${GATE}<w:sdtContent>${para(run("The gate."))}${para(run("It is shut."))}</w:sdtContent></w:sdt>`),
    'content control "gate tag"',
    'w:val="gate&#10;tag"',
  ],
];

describe("a name with a line break in it", () => {
  it.each(FILES)("of %s stands on one line, and a line elsewhere is saved", async (_, made, shown, kept) => {
    const path = made();
    await runAo(["open", path], {});
    expect(bodyLines(path).some((l) => l.includes(shown)), bodyLines(path).join("\n")).toBe(true);
    editBody(path, (lines) => lines.map((l) => l.replace("is old", "is young")));
    const saved = await runAo(["save", path], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(path)).toContain("is young");
    expect(mainXml(path) + mainXml(path, "/word/styles.xml")).toContain(kept);
  });

  it("of a reviewer takes the decision on its line", async () => {
    const path = FILES[1]?.[1]() ?? "";
    await runAo(["open", path], {});
    turn(path, () => true, "pending", "accept");
    const saved = await runAo(["save", path], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(path)).not.toContain("<w:ins");
    expect(bodyLines(path).join("\n")).toContain("Bring gloves");
  });

  it("of a file property leaves the line of the properties whole, where another is set", async () => {
    const path = wordFile("title.docx", LAST, undefined, "Orchard\nnotes", { company: "" });
    await runAo(["open", path], {});
    const styles = `${path}.ao/styles.md`;
    writeFileSync(styles, readFileSync(styles, "utf8").replace('company ""', 'company "Orchard House"'));
    const saved = await runAo(["save", path], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(path, "/docProps/app.xml")).toContain("<Company>Orchard House</Company>");
    expect(mainXml(path, "/docProps/core.xml")).toContain("<dc:title>Orchard\nnotes</dc:title>");
  });
});
