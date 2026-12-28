// Two tables in a row. Word joins two tables that touch into one, so a paragraph stands between them: a Word file's
// shows as its bare {anchor} line and stays through a save. In the folder an empty line between two tables' lines parts
// them, and wherever a new table would touch another the save writes the empty paragraph Word keeps there, directly
// and tracked, and says so.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { decided } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows
    .map(
      (r) =>
        `<w:tr>${r.map((t) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`).join("")}</w:tr>`,
    )
    .join("")}</w:tbl>`;

/** The body's blocks in order: "T" for a table and its rows' first words, "P" for a paragraph and its words. */
const blocks = (file: string): string[] => blocksIn(mainXml(file));
function blocksIn(xml: string): string[] {
  const body = /<w:body>([\s\S]*)<\/w:body>/u.exec(xml)?.[1] ?? "";
  const words = (x: string): string =>
    [...x.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
  return [...body.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map((m) =>
    m[0].startsWith("<w:tbl>")
      ? `T ${[...m[0].matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) => words(r[0])).join(" / ")}`
      : `P ${words(m[0])}`,
  );
}

const ROTA = (): string =>
  wordFile(
    "Allotment rota.docx",
    [
      p("Allotment rota", "Title"),
      p("Who does what."),
      table([
        ["Mon", "Weeding"],
        ["Tue", "Watering"],
      ]),
      "<w:p/>",
      table([
        ["Rake", "Shed"],
        ["Seeds", "Tin"],
      ]),
      p("Thank you."),
    ].join(""),
  );
const PLAIN = (): string =>
  wordFile(
    "Allotment rota.docx",
    [p("Allotment rota", "Title"), p("Who does what."), p("Thank you.")].join(""),
  );

/** The lines with `added` after the line holding `after`. */
const after =
  (has: string, ...added: string[]) =>
  (ls: string[]): string[] => {
    const k = ls.findIndex((l) => l.includes(has));
    return [...ls.slice(0, k + 1), ...added, ...ls.slice(k + 1)];
  };

describe("two tables in a row", () => {
  it("a Word file's empty paragraph between two tables shows as its anchor alone and stays through a save", async () => {
    const file = ROTA();
    const before = /<w:tbl>[\s\S]*<\/w:tbl>/u.exec(mainXml(file))?.[0];
    await runAo(["open", file], {});
    const lines = bodyLines(file);
    const at = lines.findIndex((l) => l.includes("| Tue | Watering |"));
    expect(lines[at + 1]).toMatch(/^\{[0-9a-z]{6}\}$/u);
    editBody(file, (ls) => ls.map((l) => l.replace("Thank you.", "Thank you all.")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(/<w:tbl>[\s\S]*<\/w:tbl>/u.exec(mainXml(file))?.[0]).toBe(before);
  });

  for (const track of [false, true])
    it(`two new tables an empty line apart are two tables with Word's empty paragraph between${track ? ", tracked" : ""}`, async () => {
      const file = PLAIN();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      const rows = [
        "| Mon | Weeding |",
        "| Tue | Watering |",
        "",
        "| Rake | Shed |",
        "| Seeds | Tin |",
      ];
      editBody(file, after("Who does what.", ...rows));
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      expect(blocks(file)).toEqual([
        "P Allotment rota",
        "P Who does what.",
        "T MonWeeding / TueWatering",
        "P ",
        "T RakeShed / SeedsTin",
        "P Thank you.",
      ]);
      expect(saved.text).toMatch(/empty paragraph between this table and the one beside it/u);
    });

  it("rows after a table's last row, a line of look words between, are a new table, not rows of that one", async () => {
    const file = ROTA();
    await runAo(["open", file], {});
    editBody(file, after("| Seeds | Tin |", "[Normal]", "| Gloves | Box |", "| Twine | Hook |"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(blocks(file).slice(4)).toEqual([
      "T RakeShed / SeedsTin",
      "P ",
      "T GlovesBox / TwineHook",
      "P Thank you.",
    ]);
  });

  it("the empty paragraph between two tables stays when its line is deleted, and the receipt says so", async () => {
    const file = ROTA();
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.filter((l) => !/^\{[0-9a-z]{6}\}$/u.test(l)));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toMatch(/empty paragraph between two tables stays/u);
    expect(blocks(file).slice(2, 5)).toEqual([
      "T MonWeeding / TueWatering",
      "P ",
      "T RakeShed / SeedsTin",
    ]);
  });

  for (const track of [false, true])
    it(`all the lines between two tables taken out leave an empty paragraph between them${track ? ", tracked" : ""}`, async () => {
      const file = wordFile("Allotment rota.docx", [table([["Rake", "Shed"]]), p("Bring gloves."), p("And twine."), table([["Seeds", "Tin"]]), p("Thank you.")].join(""));
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) => ls.filter((l) => !/gloves|twine/u.test(l)));
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain("it keeps two tables apart, which Word would join into one");
      const now = track ? decided(file, "accept") : mainXml(file);
      expect(blocksIn(now)).toEqual(["T RakeShed", "P ", "T SeedsTin", "P Thank you."]);
    });

  for (const track of [false, true])
    it(`lines moved into a new table above another table leave a paragraph between the two${track ? ", tracked" : ""}`, async () => {
      const file = wordFile(
        "Allotment rota.docx",
        [
          p("Allotment rota", "Title"),
          p("Who does what."),
          table([["Rake", "Shed"]]),
          p("Thank you."),
        ].join(""),
      );
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (ls) =>
        ls.map((l) =>
          l.replace(
            /^(\{[0-9a-z]{6}\}) (\[Title\] Allotment rota|Who does what\.)$/u,
            "$1 | $2 | x |",
          ),
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit).toBe(0);
      const kinds = blocks(file).filter(
        (b) => !b.startsWith("P Allotment") && !b.startsWith("P Who"),
      );
      const tables = kinds.flatMap((b, i) => (b.startsWith("T ") ? [i] : []));
      expect(tables).toHaveLength(2);
      expect(tables[1]).toBeGreaterThan((tables[0] ?? 0) + 1);
    });
});
