// A table of contents kept to the headings, as Word's Update Table keeps it: the guide says whether it is out of date,
// and a save that changes the file rebuilds its entries from the headings its switches collect, tracked as Word tracks
// an update. With no converter here, the receipt says its page numbers were not checked.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TABS = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>';
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${run(text)}</w:p>`;
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const INSTR = ' TOC \\o "1-2" \\h \\z \\u ';
const entry = (style: string, words: string, page: string, before = "", after = ""): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/>${TABS}</w:pPr>${before}<w:r><w:t xml:space="preserve">${words}</w:t><w:tab/><w:t>${page}</w:t></w:r>${after}</w:p>`;
const BEGIN = `${fld("begin")}<w:r><w:instrText xml:space="preserve">${INSTR}</w:instrText></w:r>${fld("separate")}`;
const PAGE = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

/** A report whose table of contents lists `entries`, each [style, words, page], over three headings. */
function report(entries: readonly (readonly [string, string, string])[]): string {
  const last = entries.length - 1;
  const toc = entries.map(([style, words, page], k) =>
    entry(style, words, page, k === 0 ? BEGIN : "", k === last ? fld("end") : ""),
  );
  const file = wordFile(
    "Report.docx",
    [
      para("Summer report", "Title"),
      para("Contents"),
      ...toc,
      PAGE,
      para("Summary", "Heading1"),
      para("Words of the summary."),
      para("What we ran", "Heading2"),
      para("More words."),
      PAGE,
      para("Next steps", "Heading1"),
      para("Last words."),
    ].join(""),
  );
  withStyles(
    file,
    [1, 2]
      .map(
        (k) =>
          `<w:style w:type="paragraph" w:styleId="TOC${k}"><w:name w:val="toc ${k}"/><w:basedOn w:val="Normal"/></w:style>`,
      )
      .join(""),
  );
  return file;
}

const TEMPLATE = [
  ["TOC1", "[Main heading]", "2"],
  ["TOC2", "[Subheading]", "2"],
] as const;

/** The entries the folder shows for the table of contents, as each line's field reads. */
const entriesOf = (lines: readonly string[]): string[] =>
  lines.flatMap((l) => {
    const m = /⟦field TOC: "(.*)"⟧/u.exec(l);
    return m === null ? [] : [m[1] ?? ""];
  });
const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** The heading "What we ran" renamed in the body. */
const renamed = (lines: string[]): string[] =>
  lines.map((l) =>
    l.replace("] What we ran", "] What we did").replace("## What we ran", "## What we did"),
  );

describe("a table of contents", () => {
  it("says it is out of date, and a save rebuilds its entries from the headings", async () => {
    const file = report(TEMPLATE);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(readme(file)).toContain("The table of contents is out of date");
    editBody(file, renamed);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("The table of contents was updated to the headings");
    expect(saved.text).toContain("not checked");
    const shown = entriesOf(await reopenedLines(file)).map((e) => e.replace(/⇥\d+$/u, ""));
    expect(shown).toEqual(["Summary", "What we did", "Next steps"]);
    const xml = mainXml(file);
    expect(xml.split(INSTR)).toHaveLength(2);
    expect(xml.match(/w:fldCharType="begin"/gu)).toHaveLength(1);
    expect(xml.match(/w:fldCharType="end"/gu)).toHaveLength(1);
    expect(xml).not.toMatch(/<w:(?:ins|del) /u);
    expect(xml).toMatch(/<w:pStyle w:val="TOC2"\/>[^]*?What we did/u);
    await runAo(["open", file], {});
    expect(readme(file)).toContain("Each save that changes the file keeps the table of contents");
  });

  it("records the update as Word tracks one: the old entries deleted, the new inserted", async () => {
    const file = report(TEMPLATE);
    await runAo(["open", file], {});
    editBody(file, renamed);
    const saved = await runAo(["save", file, "--track", "--author", "Dana Okafor"], {});
    expect(saved.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).toMatch(/<w:del [^>]*w:author="Dana Okafor"[^>]*>[^]*?\[Main heading\]/u);
    expect(xml).toMatch(/<w:ins [^>]*w:author="Dana Okafor"[^>]*>[^]*?What we did/u);
  });

  it("leaves a table of contents that matches its headings as it is", async () => {
    const file = report([
      ["TOC1", "Summary", "2"],
      ["TOC2", "What we ran", "2"],
      ["TOC1", "Next steps", "3"],
    ]);
    await runAo(["open", file], {});
    expect(readme(file)).toContain("Each save that changes the file keeps the table of contents");
    const toc = (xml: string): string =>
      xml.slice(xml.indexOf("Contents"), xml.indexOf("Words of"));
    const before = toc(mainXml(file));
    editBody(file, (lines) => lines.map((l) => l.replace("Last words.", "The last words.")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toContain("table of contents");
    expect(toc(mainXml(file))).toBe(before);
  });
});
