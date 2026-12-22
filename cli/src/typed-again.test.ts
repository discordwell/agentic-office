// The text of a Word file written out again with no anchors, as an agent's own script leaves it: each line is the
// paragraph or row it was, looks and all, wherever it stands now and with what its words say anew.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, look = ""): string =>
  `<w:p>${look === "" ? "" : `<w:pPr>${look}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const HEADING = '<w:pStyle w:val="Heading1"/>';
const CENTRED = '<w:jc w:val="center"/>';
const cell = (text: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr>${para(text, fill === "" ? "" : CENTRED)}</w:tc>`;
const TALL = '<w:trPr><w:trHeight w:val="700" w:hRule="exact"/></w:trPr>';
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${TALL}${cell("Boat", "DDEBF7")}${cell("Berth", "DDEBF7")}</w:tr><w:tr>${cell("Coble")}${cell("4")}</w:tr></w:tbl>`;

const PAGE = [
  para("Berths", HEADING),
  para("The berths are given out on the first of May.", CENTRED),
  TABLE,
  para("A berth not taken up by June goes to the next boat."),
  para("Dues", HEADING),
  para("The dues for one season are paid at the office by the slip.", '<w:ind w:left="720"/>'),
  para("Whoever pays late pays a tenth more."),
].join("");

/** What a save makes of the page once its lines, with no anchors and no [ ], went through `edit`. */
async function typedAgain(edit: (lines: string[]) => string[]) {
  const file = wordFile("Slip dues.docx", PAGE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const before = mainXml(file);
  const at = join(`${file}.ao`, "body.md");
  const lines = readFileSync(at, "utf8")
    .trimEnd()
    .split("\n")
    .filter((l) => !l.includes("⟦"))
    .map((l) => l.replace(/^\{\w+\} ?(?:\[[^\]]*\] ?)*/u, "").replace(/\| (?:\[[^\]]*\] ?)+/gu, "| "));
  writeFileSync(at, `${edit(lines).join("\n")}\n`);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return { text: out.text, before, xml: mainXml(file) };
}
const paragraphs = (xml: string): string[] => xml.match(/<w:p[ >].*?<\/w:p>/gsu) ?? [];
const words = (xml: string): string[] =>
  paragraphs(xml).map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""));
const paraOf = (xml: string, has: string): string => paragraphs(xml).find((p) => p.includes(has)) ?? "";

describe("a Word file's text typed again with no anchors", () => {
  it("changes nothing where its words are the same", async () => {
    const { text, xml, before } = await typedAgain((ls) => ls);
    expect(text).toContain("no change was needed");
    expect(xml).toBe(before);
  });

  it("keeps each line's look where its words change", async () => {
    const { xml } = await typedAgain((ls) =>
      ls.map((l) =>
        l
          .replace("first of May", "second of May")
          .replace("| Berth |", "| Berth or buoy |")
          .replace("A berth not", "Any berth not"),
      ),
    );
    expect(paraOf(xml, "second")).toContain(CENTRED);
    expect(paraOf(xml, " or buoy")).toContain(CENTRED);
    expect(xml.match(/w:fill="DDEBF7"/gu)).toHaveLength(2);
    expect(xml).toMatch(/<w:trHeight [^>]*w:val="700"/u);
    expect(words(xml)).toHaveLength(words(PAGE).length);
  });

  it("moves its parts to where they are typed, with what changed in them", async () => {
    const { xml } = await typedAgain((ls) => {
      const dues = ls.indexOf("# Dues");
      return [...ls.slice(dues), ...ls.slice(0, dues)].map((l) =>
        l.replace("# Dues", "# Dues for the season").replace("a tenth more", "a fifth more"),
      );
    });
    expect(words(xml)).toEqual([
      "Dues for the season",
      "The dues for one season are paid at the office by the slip.",
      "Whoever pays late pays a fifth more.",
      "Berths",
      "The berths are given out on the first of May.",
      "Boat",
      "Berth",
      "Coble",
      "4",
      "A berth not taken up by June goes to the next boat.",
    ]);
    expect(paraOf(xml, "at the office")).toContain('w:left="720"');
    expect(paraOf(xml, "are given out")).toContain(CENTRED);
    expect(xml.match(/w:fill="DDEBF7"/gu)).toHaveLength(2);
  });

  it("puts two lines that change places and words where they are typed", async () => {
    const { xml } = await typedAgain((ls) => {
      const [first = "", second = ""] = ls.slice(-2);
      return [...ls.slice(0, -2), second.replace("late", "after July"), first.replace("one season", "a season")];
    });
    expect(words(xml).slice(-2)).toEqual([
      "Whoever pays after July pays a tenth more.",
      "The dues for a season are paid at the office by the slip.",
    ]);
    expect(paraOf(xml, "at the office")).toContain('w:left="720"');
    expect(paraOf(xml, "after July")).not.toContain('w:left="720"');
  });
});

describe("a table whose line and rows are typed again with no anchors", () => {
  it.each([
    ["with a column more", [["Boat", "Berth", "Mast"], ["Coble", "4", "None"]]],
    ["with a column less", [["Boat"], ["Coble"]]],
    ["with a column written anew", [["Boat", "Place"], ["Coble", "By the slip"]]],
  ])("is the table it was, %s", async (_, rows) => {
    const file = wordFile("Slip dues.docx", PAGE);
    await runAo(["open", file], {});
    editBody(file, (lines) => {
      const bare = lines.map((l) => l.replace(/^\{\w+\} /u, ""));
      const top = bare.findIndex((l) => l.includes("| ")) + 1;
      return bare.toSpliced(top - 1, 2, ...rows.map((r) => `| ${r.join(" | ")} |`));
    });
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const xml = mainXml(file);
    expect(words(xml).slice(2, -4)).toEqual(rows.flat());
    expect(xml).toMatch(/<w:tblW [^>]*w:w="6000"/u);
    expect(xml.match(/<w:trHeight [^>]*w:val="700"/gu)).toHaveLength(1);
  });
});
