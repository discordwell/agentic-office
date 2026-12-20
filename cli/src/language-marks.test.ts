// The languages a Word file's styles and runs are marked with besides the document's own: styles.md's last line names
// each with its count after the document's language, where the file has any, so a file pasted together from another
// office's template does not read as one language when Word checks some of its words in another.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang?: string): string =>
  `<w:r>${lang === undefined ? "" : `<w:rPr><w:lang ${lang}/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (style: string | null, ...runs: string[]): string =>
  `<w:p>${style === null ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${runs.join("")}</w:p>`;

/** Normal and the first heading style marked `lang` (attributes), as a file made from another office's template. */
const markStyles = (file: string, lang: string): void =>
  editStyles(file, (xml) =>
    xml
      .replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        `<w:name w:val="Normal"/><w:qFormat/><w:rPr><w:lang ${lang}/></w:rPr>`,
      )
      .replace(
        '<w:szCs w:val="32"/></w:rPr>',
        `<w:szCs w:val="32"/><w:lang ${lang}/></w:rPr>`,
      ),
  );

/** A short notice: its default en-US, Normal and the heading style marked nl-NL, three runs it-IT, one en-US. */
function pasted(): string {
  const file = wordFile(
    "Notice.docx",
    [
      para("Heading1", run("Bring your own cup", 'w:val="it-IT"')),
      para(null, run("The kettle is on from ten.", 'w:val="it-IT"')),
      para(null, run("Biscuits are shared.", 'w:val="en-US"'), run(" Crumbs go in the bin.", 'w:val="it-IT"')),
      para(null, run("Wash up before you leave.")),
    ].join(""),
  );
  markStyles(file, 'w:val="nl-NL"');
  return file;
}

const propsLine = (file: string): string =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("File properties: ")) ?? "";

describe("the languages a file is marked with besides its own", () => {
  it("names each after the document's language, with how many styles and runs carry it", async () => {
    const file = pasted();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(propsLine(file)).toMatch(
      /language "en-US" · also marked "nl-NL \(2 styles\), it-IT \(3 runs\)"$/u,
    );
  });

  it("shows only the document's language where every mark is a copy of it", async () => {
    const file = wordFile(
      "Plain.docx",
      para(null, run("One tongue only.", 'w:val="en-US"'), run(" And more of it.")),
    );
    markStyles(file, 'w:val="en-US"');
    await runAo(["open", file], {});
    expect(propsLine(file)).toMatch(/ · language "en-US"$/u);
  });

  it("counts an East Asian mark only where the text holds East Asian script", async () => {
    const latin = wordFile(
      "Latin.docx",
      para(null, run("Plain words.", 'w:val="en-US" w:eastAsia="zh-CN"')),
    );
    await runAo(["open", latin], {});
    expect(propsLine(latin)).toMatch(/ · language "en-US"$/u);
    const mixed = wordFile(
      "Mixed.docx",
      para(null, run("Plain words.", 'w:val="en-US" w:eastAsia="zh-CN"'), run("中文的句子。")),
    );
    await runAo(["open", mixed], {});
    expect(propsLine(mixed)).toMatch(/language "en-US" · also marked "zh-CN \(1 run\)"$/u);
  });
});
