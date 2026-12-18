// A table cell holds paragraphs as a page does. A row line shows each cell paragraph's style tag, heading or list
// marker and label as a line shows them, and a save writes them so: in a cell the file has, directly and tracked, each
// new paragraph a tracked insertion of its own; and a file whose cells hold a heading and a list keeps them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${r(t)}</w:p>`;
const cell = (...paras: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(
  p("Opening hours", "Heading1"),
  p("Monday", "ListBullet"),
  p("Tuesday", "ListBullet"),
)}${cell(p("Plain words"))}</w:tr><w:tr>${cell(p("First step", "ListNumber"))}${cell(p("Other"))}</w:tr><w:tr>${cell(p("Last"))}${cell(p("Row"))}</w:tr></w:tbl>`;
const club = (): string =>
  wordFile(
    "Club notes.docx",
    [p("Club notes", "Title"), p("Read this first."), TABLE, p("After the table.")].join(""),
  );

/**
 * Each paragraph of the table cell that holds `words`: its style id ("-" for none), its words, and whether they are a
 * tracked insertion (its mark aside: a paragraph added after a cell's last is written as Word writes Enter there).
 */
function cellParas(file: string, words: string): { style: string; text: string; ins: boolean }[] {
  const tc = [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].find((m) =>
    m[0].includes(words),
  );
  return [...(tc?.[0] ?? "").matchAll(/<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map((m) => ({
    style: /<w:pStyle w:val="([^"]+)"/u.exec(m[0])?.[1] ?? "-",
    text: [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
    ins: m[0].replace(/<w:pPr>[\s\S]*?<\/w:pPr>/u, "").includes("<w:ins "),
  }));
}

const lineWith = (lines: readonly string[], words: string): string =>
  lines.find((l) => l.includes(words)) ?? "";
const ANCHOR = "\\{[0-9a-z]{6}\\}";

/** A paragraph as Word writes one: its ids, and a list item's own numbering beside List Paragraph. */
const wordP = (id: number, t: string, style?: string, num?: number): string => {
  const props = [
    style === undefined ? "" : `<w:pStyle w:val="${style}"/>`,
    num === undefined ? "" : `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr>`,
  ].join("");
  return `<w:p w14:paraId="1A2B3C${id}0" w14:textId="77777777" w:rsidR="00C41A2B" w:rsidRDefault="00C41A2B">${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r><w:t>${t}</w:t></w:r></w:p>`;
};
const LIST_PARAGRAPH =
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>';
const tableOf = (xml: string): string => /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml)?.[0] ?? "";

describe("a cell's paragraphs as lines", () => {
  it("a row line shows a cell's heading and list items as body lines show them", async () => {
    const file = club();
    await runAo(["open", file], {});
    const line = lineWith(bodyLines(file), "Opening hours");
    expect(line).toMatch(
      new RegExp(
        `\\| # Opening hours ¶ ${ANCHOR} - ⟨•⟩ Monday ¶ ${ANCHOR} - ⟨•⟩ Tuesday \\| Plain words \\|$`,
        "u",
      ),
    );
    // A numbered item beside two bulleted ones shows its style: most of the cells' items have List Bullet.
    expect(lineWith(bodyLines(file), "First step")).toMatch(
      /\| \[List Number\] - ⟨1\.⟩ First step \| Other \|$/u,
    );
  });

  it("a file as Word writes one, its cell holding a heading and a list, keeps the table as it was through a save", async () => {
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4675"/><w:gridCol w:w="4675"/></w:tblGrid><w:tr w:rsidR="00C41A2B"><w:tc><w:tcPr><w:tcW w:w="4675" w:type="dxa"/></w:tcPr>${wordP(1, "Kit to bring", "Heading1")}${wordP(2, "Boots", "ListParagraph", 1)}${wordP(3, "Gloves", "ListParagraph", 1)}</w:tc><w:tc><w:tcPr><w:tcW w:w="4675" w:type="dxa"/></w:tcPr>${wordP(4, "Plain words")}</w:tc></w:tr></w:tbl>`;
    const file = wordFile(
      "Walk notes.docx",
      `${wordP(5, "Walk notes", "Title")}${tbl}${wordP(6, "Meet at nine.")}`,
    );
    withStyles(file, LIST_PARAGRAPH);
    const before = tableOf(mainXml(file));
    await runAo(["open", file], {});
    expect(lineWith(bodyLines(file), "Kit to bring")).toMatch(
      new RegExp(
        `\\| # Kit to bring ¶ ${ANCHOR} - ⟨•⟩ Boots ¶ ${ANCHOR} - ⟨•⟩ Gloves \\| Plain words \\|$`,
        "u",
      ),
    );
    editBody(file, (ls) => ls.map((l) => l.replace("Meet at nine.", "Meet at ten.")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(await reopenedLines(file)).toContainEqual(expect.stringMatching(/ Meet at ten\.$/u));
    expect(tableOf(mainXml(file))).toBe(before);
  });

  it("an item's words edited in such a cell keep its style and list, and the heading stays a heading", async () => {
    const file = club();
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("Tuesday", "Thursday")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(cellParas(file, "Opening hours").map((x) => `${x.style} ${x.text}`)).toEqual([
      "Heading1 Opening hours",
      "ListBullet Monday",
      "ListBullet Thursday",
    ]);
    expect(lineWith(await reopenedLines(file), "Thursday")).toMatch(/- ⟨•⟩ Thursday \|/u);
  });

  for (const track of [false, true])
    it(`a heading and two items written into a cell the file has are a heading and list items there${track ? ", each a tracked insertion of its own" : ""}`, async () => {
      const file = club();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) =>
        ls.map((l) => l.replace("| Row |", "| Row ¶ # Notes ¶ - alpha ¶ - beta |")),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      const paras = cellParas(file, "Notes");
      expect(paras.map((x) => `${x.style} ${x.text}`)).toEqual([
        "- Row",
        "Heading1 Notes",
        "ListBullet alpha",
        "ListBullet beta",
      ]);
      expect(paras.map((x) => x.ins)).toEqual([false, track, track, track]);
      const again = lineWith(await reopenedLines(file), "Notes");
      expect(again).toMatch(
        new RegExp(
          `\\| Row ¶ ${ANCHOR} # Notes ¶ ${ANCHOR} - ⟨•⟩ alpha ¶ ${ANCHOR} - ⟨•⟩ beta \\|$`,
          "u",
        ),
      );
    });

  it("a numbered item in a new row's cell goes on from the cell above where its number does, and 1. starts again", async () => {
    const file = club();
    await runAo(["open", file], {});
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("First step"));
      return [
        ...ls.slice(0, at + 1),
        "| 2. Second step | x |",
        "| 1. Again | y |",
        ...ls.slice(at + 1),
      ];
    });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    // Each takes the numbered items' style, which shows as a tag only where most of the cells' items have another.
    for (const words of ["Second step", "Again"])
      expect(cellParas(file, words).map((x) => `${x.style} ${x.text}`)).toEqual([
        `ListNumber ${words}`,
      ]);
    const lines = await reopenedLines(file);
    const tag = "(?:\\[List Number\\] )?";
    expect(lineWith(lines, "Second step")).toMatch(
      new RegExp(`\\| ${tag}- ⟨2\\.⟩ Second step \\| x \\|$`, "u"),
    );
    expect(lineWith(lines, "Again")).toMatch(
      new RegExp(`\\| ${tag}- ⟨1\\.⟩ Again \\| y \\|$`, "u"),
    );
  });
});
