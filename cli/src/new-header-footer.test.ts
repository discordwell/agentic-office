// A header or footer the file lacks, made by its header-footer.md line, as Word's Insert > Header makes one: a part in
// the file's Header or Footer style (Word's own where the file has none) for the section the line names, its words and
// look as any line's, its page numbers ⟦field PAGE⟧ and ⟦field NUMPAGES⟧ as the folder shows a field, and a first page
// without it. Tracked, the words are the turn's insertion and the part is no revision: no revision records a header's
// reference (CT_SectPrBase, which w:sectPrChange holds, has none).
import { chmodSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withStyles, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** A4, one-inch margins: the text is 9026 twips across. */
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const LINES = [
  "The ferry leaves the north pier at seven and returns at six.",
  "Bicycles travel free on the lower deck when there is room.",
  "Tickets bought on board cost a little more than those from the kiosk.",
];
const body = (): string => LINES.map((t) => para(t)).join("");
/** One section and no header or footer. */
const bare = (): string =>
  wordFileWithParts("Sailings.docx", `${body()}<w:sectPr>${SETUP}</w:sectPr>`, []);
/** Two sections, the first ended by its last paragraph's properties, and no header or footer. */
const twoParts = (): string =>
  wordFileWithParts(
    "Sailings.docx",
    `${para("Summer sailings")}<w:p><w:pPr><w:sectPr>${SETUP}</w:sectPr></w:pPr><w:r><w:t>Last summer line.</w:t></w:r></w:p>${para("Winter sailings")}<w:sectPr>${SETUP}</w:sectPr>`,
    [],
  );

const hfPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
const hfLines = (file: string): string[] =>
  readFileSync(hfPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "");
/** header-footer.md's lines with these added, as an agent's editor leaves them. */
function addLines(file: string, ...lines: string[]): void {
  expect(existsSync(hfPath(file)), "the folder holds header-footer.md").toBe(true);
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), [...hfLines(file), ...lines, ""].join("\n"));
}
/** A line's words after its anchor; the ↳ lines of pending changes left out. */
const shown = (file: string): string[] =>
  hfLines(file)
    .filter((l) => !l.trimStart().startsWith("↳"))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, "").trimEnd());

/** Each section's references, "header default", in the order the sections come. */
const sections = (file: string): string[][] =>
  (mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? []).map((s) =>
    [...s.matchAll(/<w:(header|footer)Reference w:type="(\w+)"/gu)].map((m) => `${m[1]} ${m[2]}`),
  );
/** The part a section's reference of `kind` and `type` names, read whole. */
function partOf(file: string, section: number, kind: string, type = "default"): string {
  const sect = (mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [])[section] ?? "";
  const id = new RegExp(`<w:${kind}Reference w:type="${type}" r:id="(\\w+)"`, "u").exec(sect)?.[1];
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${id ?? "none"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
  return target === undefined ? "" : mainXml(file, `/word/${target}`);
}
/** A field's code and its stored result, as Word writes a complex field. */
const fieldOf = (xml: string, code: string): string | undefined =>
  new RegExp(
    `<w:instrText[^>]*> ${code} </w:instrText></w:r><w:r>(?:<w:rPr>[\\s\\S]*?</w:rPr>)?<w:fldChar w:fldCharType="separate"/></w:r><w:r>(?:<w:rPr>[\\s\\S]*?</w:rPr>)?<w:t[^>]*>([^<]*)</w:t>`,
    "u",
  ).exec(xml)?.[1];
const styleOf = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";
const PAGE_X_OF_Y = "[section 1 · header · right-aligned] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧";

describe("a header the file lacks", () => {
  it.each([[[]], [["--track"]]] as const)(
    "is made by a header-footer.md line: Page X of Y at the top right, in Word's Header style (%j)",
    async (flags) => {
      const file = bare();
      expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
      expect(existsSync(hfPath(file)) && hfLines(file).length).toBe(0);
      addLines(file, PAGE_X_OF_Y);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(sections(file)).toEqual([["header default"]]);
      const xml = partOf(file, 0, "header");
      expect(xml).toMatch(/<w:pStyle w:val="Header"\/>/u);
      expect(xml).toMatch(/<w:jc w:val="right"\/>/u);
      // Each page field keeps a stored result, so a viewer that does not count the pages shows a number.
      expect({ page: fieldOf(xml, "PAGE"), pages: fieldOf(xml, "NUMPAGES") }).toEqual({
        page: "1",
        pages: "1",
      });
      // Word's own Header: centre and right tab stops at the middle and the right edge of the text.
      expect(styleOf(file, "Header")).toMatch(
        /<w:tab w:val="center" w:pos="4513"\/><w:tab w:val="right" w:pos="9026"\/>/u,
      );
      expect(shown(file)).toEqual([
        '[section 1 · header · right-aligned] Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "1"⟧',
      ]);
      // Tracked, its words are an insertion; the part and its empty paragraph's mark are no revision.
      const tracked = flags.length > 0;
      expect({
        words: /<w:ins [^>]*><w:r>[\s\S]*Page /u.test(xml),
        mark: /<w:rPr><w:ins /u.test(xml),
        section: /w:sectPrChange/u.test(mainXml(file)),
      }).toEqual({ words: tracked, mark: false, section: false });
    },
  );

  it("takes the file's own Header style where it has one", async () => {
    const file = bare();
    const own =
      '<w:style w:type="paragraph" w:styleId="Kopfzeile"><w:name w:val="header"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr></w:style>';
    withStyles(file, own);
    await runAo(["open", file], {});
    addLines(file, "[section 1 · header] Ferry times");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(partOf(file, 0, "header")).toMatch(/<w:pStyle w:val="Kopfzeile"\/>/u);
    expect(styleOf(file, "Header")).toBe("");
  });
});

describe("a footer the file lacks", () => {
  it.each([[[]], [["--track"]]] as const)(
    "holds a title at the left and the page number at the Footer style's right tab stop, as Word lays one out (%j)",
    async (flags) => {
      const file = bare();
      await runAo(["open", file, ...flags], {});
      addLines(file, "[section 1 · footer] Ferry times⇥⇥⟦field PAGE⟧");
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      const xml = partOf(file, 0, "footer");
      expect(xml).toMatch(/<w:pStyle w:val="Footer"\/>/u);
      expect(styleOf(file, "Footer")).toMatch(/<w:tab w:val="right" w:pos="9026"\/>/u);
      expect(xml).toMatch(/Ferry times<\/w:t><w:tab\/><w:tab\/>[\s\S]*<w:instrText[^>]*> PAGE </u);
      expect(fieldOf(xml, "PAGE")).toBe("1");
      expect(shown(file)).toEqual(['[section 1 · footer] Ferry times⇥⇥⟦field PAGE: "1"⟧']);
    },
  );

  it("takes its own tab stops from its line's [ ], as a body line does", async () => {
    const file = bare();
    await runAo(["open", file], {});
    addLines(file, "[section 1 · footer · tabs 300 pt right] Ferry times⇥⟦field PAGE⟧");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(partOf(file, 0, "footer")).toMatch(/<w:tab w:val="right" w:pos="6000"\/>/u);
    expect(shown(file)).toEqual([
      '[section 1 · footer · tabs 300 pt right] Ferry times⇥⟦field PAGE: "1"⟧',
    ]);
  });
});

describe("a first page without the header", () => {
  it.each([[[]], [["--track"]]] as const)(
    "is different first page on the section's line, its first page given an empty header (%j)",
    async (flags) => {
      const file = bare();
      await runAo(["open", file, ...flags], {});
      editBody(file, (ls) =>
        ls.map((l) =>
          l.includes("⟦end of the document⟧") ? l.replace("]", " · different first page]") : l,
        ),
      );
      addLines(file, PAGE_X_OF_Y);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      const sect = mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/u)?.[0] ?? "";
      expect(sect).toMatch(/<w:titlePg\/>/u);
      expect(sections(file)[0]).toEqual(expect.arrayContaining(["header default", "header first"]));
      expect(partOf(file, 0, "header")).toMatch(/Page /u);
      // The first page's own header holds no words.
      expect(partOf(file, 0, "header", "first")).not.toMatch(/<w:t[ >]/u);
      // Tracked, Different First Page is recorded as the section's change, the old properties without it.
      const change = /<w:sectPrChange[\s\S]*?<\/w:sectPrChange>/u.exec(mainXml(file))?.[0];
      expect(change === undefined ? null : /titlePg/u.test(change)).toBe(
        flags.length > 0 ? false : null,
      );
      const end = readFileSync(join(`${file}.ao`, "body.md"), "utf8");
      expect(end).toMatch(/different first page\] ⟦end of the document⟧/u);
    },
  );

  it("is also a first-page line in header-footer.md, which gives the first page its own words", async () => {
    const file = bare();
    await runAo(["open", file], {});
    addLines(file, "[section 1 · first-page header · centered] Ferry times", PAGE_X_OF_Y);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toMatch(/<w:titlePg\/>/u);
    expect(partOf(file, 0, "header", "first")).toMatch(/Ferry times/u);
    expect(partOf(file, 0, "header")).toMatch(/NUMPAGES/u);
  });
});

describe("a header for one section of two", () => {
  it("is made for the section its line names, the other left without one", async () => {
    const file = twoParts();
    await runAo(["open", file], {});
    addLines(file, "[section 2 · header] Winter crossings");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toEqual([[], ["header default"]]);
    expect(partOf(file, 1, "header")).toMatch(/Winter crossings/u);
  });

  it("made for the first section shows on the second, which names none of its own", async () => {
    const file = twoParts();
    await runAo(["open", file, "--track"], {});
    addLines(file, "[section 1 · header] Page ⟦field PAGE⟧");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sections(file)).toEqual([["header default"], []]);
    expect(shown(file)).toEqual(['[sections 1, 2 · header] Page ⟦field PAGE: "1"⟧']);
  });
});

describe("a header the file has", () => {
  it("takes a page count after its page number, written as a field", async () => {
    const file = wordFileWithParts(
      "Sailings.docx",
      `${body()}<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/>${SETUP}</w:sectPr>`,
      [
        {
          id: "rIdH1",
          file: "header1.xml",
          kind: "header",
          blocks: `<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
        },
      ],
    );
    await runAo(["open", file], {});
    chmodSync(hfPath(file), 0o644);
    writeFileSync(
      hfPath(file),
      hfLines(file)
        .map((l) => `${l} of ⟦field NUMPAGES⟧`)
        .join("\n"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(fieldOf(partOf(file, 0, "header"), "NUMPAGES")).toBe("1");
    expect(shown(file)).toEqual([
      '[section 1 · header] Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "1"⟧',
    ]);
  });
});
