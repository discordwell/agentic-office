// Headings whose level is set on the paragraph and not by its style, as an old contract's are: a new heading typed as
// the folder shows them, "# Keys", is one of them, with the level, the style and the next number.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { level, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const head = (words: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="ShedHead"/><w:outlineLvl w:val="0"/></w:pPr>${run(words)}</w:p>`;

for (const args of [[], ["--track"]])
  it(`a new heading takes the level the old ones have set by hand${args.length > 0 ? ", tracked" : ""}`, async () => {
    const file = wordMadeFile(
      "Shed rules.docx",
      [head("Tools"), para("Tools are hung up."), head("Doors"), para("Doors are shut.")].join(""),
      {
        numbering: {
          abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="singleLevel"/>${level(0, "%1.", 720, 360)}</w:abstractNum>`,
          nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
        },
      },
    );
    withStyles(
      file,
      '<w:style w:type="paragraph" w:customStyle="1" w:styleId="ShedHead"><w:name w:val="Shed Head"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr></w:style>',
    );
    await runAo(["open", file, ...args], {});
    editBody(file, inserted("Tools are hung up.", "# Keys", "Keys hang by the door."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const heads = bodyLines(file).filter((l) => l.includes("# "));
    expect(heads.map((l) => l.replace(/^\{\w+\} /u, ""))).toEqual(["# ⟨1.⟩ Tools", "# ⟨2.⟩ Keys", "# ⟨3.⟩ Doors"]);
    expect(mainXml(file)).toMatch(
      /<w:pStyle w:val="ShedHead"\/><w:outlineLvl w:val="0"\/>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<\/w:pPr>(?:<w:ins [^>]*>)?<w:r>(?:(?!<\/w:r>).)*Keys</u,
    );
  });
