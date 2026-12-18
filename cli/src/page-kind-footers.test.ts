// A header-footer.md line for a first page or even pages that draw no footer of their own. Word draws a first-page
// footer only in a section with Different First Page (w:titlePg) and an even-page one only under Different Odd & Even
// Pages (w:evenAndOddHeaders), ISO 29500 §17.10.5 and §17.10.1; else those pages show the footer every page shows. A
// first-page line gives its section Different First Page and that footer; an even-page one is refused, the refusal
// saying so, and the way it names works: following it does not bring the same refusal back.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const ref = (type: string, id: string): string =>
  `<w:footerReference w:type="${type}" r:id="${id}"/>`;
const footer = (id: string, text: string): StoryPart => ({
  id,
  file: `footer-${id}.xml`,
  kind: "footer",
  blocks: para(text),
});
/** Two sections, Word's way: the first ends in its last paragraph's properties, the second in the body's. */
const twoSections = (first: string, last: string, parts: readonly StoryPart[]): string =>
  wordFileWithParts(
    "Report.docx",
    `${para("Cover.")}<w:p><w:pPr><w:sectPr>${first}${SETUP}</w:sectPr></w:pPr><w:r><w:t>End of cover.</w:t></w:r></w:p>${para("Body one.")}<w:sectPr>${last}${SETUP}</w:sectPr>`,
    parts,
  );
/** A cover with Different First Page and a first-page footer; the body's section has neither and shows its footer. */
const cover = (): string =>
  twoSections(`${ref("default", "rIdF1")}${ref("first", "rIdF2")}<w:titlePg/>`, "", [
    footer("rIdF1", "Default footer"),
    footer("rIdF2", "Cover first footer"),
  ]);
/** An even-page footer Word keeps after Different Odd & Even Pages is turned off: no even page draws it. */
const evenOff = (): string =>
  twoSections(`${ref("default", "rIdF1")}${ref("even", "rIdF3")}`, "", [
    footer("rIdF1", "Default footer"),
    footer("rIdF3", "Even footer"),
  ]);

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
const hfLines = (file: string): string[] =>
  readFileSync(hfPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "");
function addFooterLine(file: string, line: string): void {
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), [...hfLines(file), line, ""].join("\n"));
}
/** The receipt's sentence on the one header-footer.md line it names, without its line number. */
const saidOn = (text: string): string =>
  (text.split("\n").find((l) => l.startsWith("- header-footer.md line ")) ?? "").replace(
    /^- header-footer\.md line \d+: /u,
    "",
  );
/** Section 2's line in body.md, which ends it, given its own footer. */
function ownFooterOnSection2(file: string): void {
  editBody(file, (ls) =>
    ls.map((l) =>
      !l.includes("⟦end of the document⟧")
        ? l
        : l.includes("footer as the section before")
          ? l.replace("footer as the section before", "own footer")
          : l.replace("] ⟦end", " · own footer] ⟦end"),
    ),
  );
}

describe("a footer line for a page kind a section does not draw", () => {
  it.each([["even pages", evenOff, "even-page footer"]] as const)(
    "of the last section's %s is told what it shows, and the way out holds",
    async (_, make, kind) => {
      const file = make();
      await runAo(["open", file], {});
      addFooterLine(file, `[section 2 · ${kind}] New words`);
      const first = await runAo(["save", file], {});
      const said = saidOn(first.text);
      expect(first.exit).toBe(1);
      // Section 2 does not draw a footer of this kind, so it does not show the one before's.
      expect(said).not.toContain("it shows the one before it");
      expect(said).toContain("own footer");
      // The way the refusal names: section 2's line in body.md gives it its own footer, saved; the line again.
      ownFooterOnSection2(file);
      await runAo(["save", file], {});
      expect(hfLines(file).some((l) => /\[section 2 · footer\]/u.test(l))).toBe(true);
      const kept = hfLines(file).filter((l) => !l.endsWith(" New words"));
      chmodSync(hfPath(file), 0o644);
      writeFileSync(hfPath(file), [...kept, `[section 2 · ${kind}] New words`, ""].join("\n"));
      const again = saidOn((await runAo(["save", file], {})).text);
      expect(again).not.toBe(said);
      expect(again).toContain("[section 2 · footer]");
    },
  );

  it.each([
    ["the last section's", cover, 1],
    [
      "the first section's",
      () => twoSections(ref("default", "rIdF1"), "", [footer("rIdF1", "Default footer")]),
      0,
    ],
  ] as const)(
    "of %s first page gives that section a different first page, its footer there those words",
    async (_, make, k) => {
      const file = make();
      await runAo(["open", file], {});
      addFooterLine(file, `[section ${k + 1} · first-page footer] New words`);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      const sect = mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu)?.[k] ?? "";
      expect(sect).toMatch(/<w:titlePg\/>/u);
      expect(sect).toMatch(/<w:footerReference w:type="first"/u);
      expect(
        hfLines(file).some((l) => l.endsWith(`[section ${k + 1} · first-page footer] New words`)),
      ).toBe(true);
    },
  );
});

describe("a footer line for a section's every page", () => {
  it("of the last section, which shows the one before's, is told to give it its own", async () => {
    const file = cover();
    await runAo(["open", file], {});
    addFooterLine(file, "[section 2 · footer] New words");
    const saved = await runAo(["save", file], {});
    expect(saidOn(saved.text)).toContain("own footer");
  });

  it("of the first section, which shows none, makes it one, and the section after keeps its own", async () => {
    const file = twoSections("", ref("default", "rIdF1"), [footer("rIdF1", "Body footer")]);
    await runAo(["open", file], {});
    addFooterLine(file, "[section 1 · footer] New words");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(hfLines(file).some((l) => l.endsWith("[section 1 · footer] New words"))).toBe(true);
    expect(hfLines(file).some((l) => l.endsWith("[section 2 · footer] Body footer"))).toBe(true);
  });
});
