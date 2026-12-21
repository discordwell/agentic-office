// The languages a Word file's styles and runs are marked with besides the document's own: styles.md's last line names
// each with its count after the document's language, where the file has any, so a file pasted together from another
// office's template does not read as one language when Word checks some of its words in another. Taking a language
// out of that item takes its marks off, and the receipt says what was taken off and what other languages stay.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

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

/** styles.md's properties line rewritten by `edit`. */
function editLine(file: string, edit: (line: string) => string): void {
  const path = join(`${file}.ao`, "styles.md");
  chmodSync(path, 0o644);
  const text = readFileSync(path, "utf8");
  writeFileSync(
    path,
    text
      .split("\n")
      .map((l) => (l.startsWith("File properties: ") ? edit(l) : l))
      .join("\n"),
  );
}

/** Each w:lang of a part, as written. */
const langs = (xml: string): string[] => xml.match(/<w:lang [^>]*\/>/gu) ?? [];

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

describe("taking a language out of the line", () => {
  it("takes every mark off when the item goes, and says what it took off", async () => {
    const file = pasted();
    await runAo(["open", file], {});
    editLine(file, (l) => l.replace(/ · also marked "[^"]*"/u, ""));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      "nl-NL taken off 2 styles and it-IT off 3 runs: every word now follows en-US",
    );
    expect(langs(mainXml(file, "/word/styles.xml"))).toEqual([
      '<w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/>',
    ]);
    expect(langs(mainXml(file))).toEqual(['<w:lang w:val="en-US"/>']);
    await runAo(["open", file, "--fresh"], {});
    expect(propsLine(file)).toMatch(/ · language "en-US"$/u);
  });

  it("takes off only what was left out, and names the language that stays", async () => {
    const file = pasted();
    await runAo(["open", file], {});
    editLine(file, (l) => l.replace("nl-NL (2 styles), ", ""));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      'nl-NL taken off 2 styles; it-IT stays on 3 runs, whose words Word checks in it-IT, not en-US: to set them to en-US, take it-IT out of "also marked"',
    );
    expect(saved.text).not.toContain("every word");
    expect(langs(mainXml(file, "/word/styles.xml"))).toHaveLength(1);
    expect(langs(mainXml(file)).filter((l) => l.includes("it-IT"))).toHaveLength(3);
    await runAo(["open", file, "--fresh"], {});
    expect(propsLine(file)).toMatch(/language "en-US" · also marked "it-IT \(3 runs\)"$/u);
  });

  it("takes a language out of the slot that holds it and leaves the others", async () => {
    const file = wordFile(
      "Slots.docx",
      para(null, run("Shelf labels.", 'w:val="it-IT" w:eastAsia="zh-CN" w:bidi="he-IL"')),
    );
    await runAo(["open", file], {});
    expect(propsLine(file)).toMatch(/also marked "it-IT \(1 run\)"$/u);
    editLine(file, (l) => l.replace(' · also marked "it-IT (1 run)"', ' · also marked ""'));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(langs(mainXml(file))).toEqual(['<w:lang w:eastAsia="zh-CN" w:bidi="he-IL"/>']);
  });

  it("refuses a count or a language the line did not show, and names the form", async () => {
    const file = pasted();
    await runAo(["open", file], {});
    const bytes = readFileSync(file);
    editLine(file, (l) => l.replace("it-IT (3 runs)", "it-IT (2 runs)"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("take a language, or its styles or its runs, out of the quotes");
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });
});

describe("changing the document's language", () => {
  it("says which languages stay marked when the also marked item is left as it is", async () => {
    const file = pasted();
    await runAo(["open", file], {});
    editLine(file, (l) => l.replace('language "en-US"', 'language "en-GB"'));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      'nl-NL stays on 2 styles and it-IT on 3 runs, whose words Word checks in those languages, not en-GB: to set them to en-GB, take them out of "also marked"',
    );
    expect(langs(mainXml(file)).filter((l) => l.includes("it-IT"))).toHaveLength(3);
    expect(langs(mainXml(file, "/word/styles.xml")).filter((l) => l.includes("nl-NL"))).toHaveLength(
      2,
    );
  });

  it("says only what it re-marked of a file whose every mark followed the old default", async () => {
    const file = wordFile("Plain.docx", para(null, run("One tongue only.", 'w:val="en-US"')));
    await runAo(["open", file], {});
    editLine(file, (l) => l.replace('language "en-US"', 'language "en-GB"'));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text.split("\n").filter((l) => l.includes("note:"))).toEqual([
      "- note: the default and 1 run that named en-US now name en-GB",
    ]);
    expect(langs(mainXml(file))).toEqual(['<w:lang w:val="en-GB"/>']);
  });
});

describe("a tracked save of the language", () => {
  it("records the runs' change as Word records a run property change, the styles' untracked and said so", async () => {
    const file = pasted();
    await runAo(["open", file, "--track"], {});
    editLine(file, (l) => l.replace(/ · also marked "[^"]*"/u, ""));
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      "Word tracks no change of a style's or the document's language, so those were set directly",
    );
    const main = mainXml(file);
    const changes =
      main.match(/<w:rPr><w:rPrChange [^>]*><w:rPr><w:lang w:val="it-IT"\/><\/w:rPr><\/w:rPrChange><\/w:rPr>/gu) ?? [];
    expect(changes).toHaveLength(3);
    const styles = mainXml(file, "/word/styles.xml");
    expect(styles).not.toContain("nl-NL");
    expect(styles).not.toContain("w:rPrChange");
  });

  it("leaves a run under another author's pending change as it is, and says its language stays", async () => {
    const pending =
      '<w:r><w:rPr><w:lang w:val="it-IT"/><w:rPrChange w:id="900" w:author="Reviewer" w:date="2026-03-02T09:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Mugs on the rack.</w:t></w:r>';
    const file = wordFile(
      "Pending.docx",
      [para(null, run("Spoons in the drawer.", 'w:val="it-IT"')), `<w:p>${pending}</w:p>`].join(""),
    );
    await runAo(["open", file, "--track"], {});
    editLine(file, (l) => l.replace(/ · also marked "[^"]*"/u, ""));
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("it-IT taken off 1 run; it-IT stays on 1 run");
    const main = mainXml(file);
    expect(main).toContain(pending);
    expect(main.match(/<w:rPrChange /gu) ?? []).toHaveLength(2);
  });
});
