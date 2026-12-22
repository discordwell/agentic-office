// The break of a section with nothing in it, deleted: its pages go, so its own header and footer go with them, and
// every other page shows what it showed. A section with words whose header the next one's would replace is not joined.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

type Kind = "header" | "footer";
const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const ref = (kind: Kind, id: string): string => `<w:${kind}Reference w:type="default" r:id="${id}"/>`;
const ends = (refs = ""): string => `<w:p><w:pPr><w:sectPr>${refs}${SETUP}</w:sectPr></w:pPr></w:p>`;
const last = (refs = ""): string => `<w:sectPr>${refs}${SETUP}</w:sectPr>`;
const part = (kind: Kind, id: string, text: string): StoryPart => ({
  id,
  file: `${kind}-${id}.xml`,
  kind,
  blocks: para(text),
});

const sections = (file: string): string[] => mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu) ?? [];
const textOf = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");
/** The words section k (from 0) shows of a kind: its own, or the nearest section's before it that has its own. */
function shown(file: string, k: number, kind: Kind): string {
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const find = new RegExp(`<w:${kind}Reference w:type="default" r:id="([^"]+)"`, "gu");
  for (let s = k; s >= 0; s--) {
    const ids = [...(sections(file)[s] ?? "").matchAll(find)].map((m) => m[1] ?? "");
    expect(ids.length, "one reference of a kind in a section").toBeLessThan(2);
    const target = new RegExp(`Id="${ids[0] ?? "-"}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1];
    if (target !== undefined) return textOf(mainXml(file, `/word/${target}`));
  }
  return "";
}
/** The header and the footer of each section. */
const pages = (file: string): string[][] =>
  sections(file).map((_, k) => [shown(file, k, "header"), shown(file, k, "footer")]);

const isBreak = (l: string): boolean => l.includes("⟦section break");
/** The body without the lines of these words, and without its nth section break lines (from 0). */
const without = (file: string, words: readonly string[], breaks: readonly number[]): void => {
  let k = -1;
  editBody(file, (ls) =>
    ls.filter((l) => (isBreak(l) ? !breaks.includes((k += 1)) : !words.some((w) => l.includes(w)))),
  );
};

const PARTS = [
  part("header", "rIdH1", "Cover"),
  part("footer", "rIdF1", "Draft 4"),
  part("header", "rIdH2", "Survey"),
  part("header", "rIdH3", "Annex"),
];
/** A cover with its own header and footer, a part with its own header that shows the cover's footer, and an annex. */
const survey = (): string =>
  wordFileWithParts(
    "Survey.docx",
    `${para("Soil survey")}${ends(ref("header", "rIdH1") + ref("footer", "rIdF1"))}${para("Clay lies under loam.")}${ends(ref("header", "rIdH2"))}${para("Pits dug.")}${last(ref("header", "rIdH3"))}`,
    PARTS,
  );
const BEFORE = [
  ["Cover", "Draft 4"],
  ["Survey", "Draft 4"],
  ["Annex", "Draft 4"],
];

/** A cover and a part, each with its own header. */
const own = (): string =>
  wordFileWithParts(
    "Survey.docx",
    `${para("Soil survey")}${ends(ref("header", "rIdH1"))}${para("Clay lies under loam.")}${last(ref("header", "rIdH2"))}`,
    PARTS,
  );
const SHOWN = [
  ["Cover", ""],
  ["Survey", ""],
];

describe("the break of a section with nothing left in it", () => {
  it("goes as the receipt told to delete it, and the other pages show what they showed", async () => {
    const file = survey();
    expect(pages(file)).toEqual(BEFORE);
    await runAo(["open", file], {});
    without(file, ["Soil survey"], []);
    const emptied = await runAo(["save", file], {});
    expect(emptied.exit, emptied.text).toBe(0);
    expect(emptied.text).toContain("leaves a section with nothing in it");
    without(file, [], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(pages(file)).toEqual(BEFORE.slice(1));
    expect(bodyLines(file).filter(isBreak)).toHaveLength(1);
  });

  it("goes in the save that deletes its words", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, ["Soil survey"], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(pages(file)).toEqual(BEFORE.slice(1));
  });

  it("two such sections go in one save, and the footer they gave the last one stays on its pages", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, ["Soil survey", "Clay lies"], [0, 1]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(pages(file)).toEqual(BEFORE.slice(2));
  });

  it("the receipt names the header that went with it, and no line of the folder's shows it now", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, ["Soil survey"], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain('header-footer.md, was line 1: deleted "Cover", as no section shows it now');
    expect(saved.text).not.toContain('deleted "Draft 4"');
    expect(readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8")).not.toContain("Cover");
  });

  it("tracked, both answers leave each page what it showed", async () => {
    for (const [how, want] of [
      ["accept", SHOWN.slice(1)],
      ["reject", SHOWN],
    ] as const) {
      const file = own();
      await runAo(["open", file, "--track"], {});
      without(file, ["Soil survey"], [0]);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(pages(file)).toEqual(SHOWN);
      editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*↳ .*) pending\b/u, `$1 ${how}`)));
      const decided = await runAo(["save", file], {});
      expect(decided.exit, decided.text).toBe(0);
      expect(pages(file)).toEqual(want);
    }
  });

  it("tracked, a break whose footer the next section shows stays, and the save says why", async () => {
    const file = survey();
    await runAo(["open", file, "--track"], {});
    without(file, ["Soil survey"], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Word tracks no change of those");
    expect(pages(file)).toEqual(BEFORE);
  });

  it("words written over its own keep their header: the break stays, and the save says why", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, [], [0]);
    editBody(file, (ls) => ls.map((l) => l.replace("Soil survey", "Survey of the north field")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("the pages before it would show the header of the section after it");
    expect(pages(file)).toEqual(BEFORE);
  });

  it("a new line where the words and the break were starts the next section", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, ["Soil survey"], [0]);
    editBody(file, (ls) => ["Two fields were dug.", ...ls]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain('deleted "Cover", as no section shows it now');
    expect(pages(file)).toEqual(BEFORE.slice(1));
    expect(textOf(mainXml(file))).toBe("Two fields were dug.Clay lies under loam.Pits dug.");
  });
});

describe("the break of a section with words", () => {
  it("is refused with what its pages would lose and how to join it all the same", async () => {
    const file = survey();
    await runAo(["open", file], {});
    without(file, [], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("the pages before it would show the header of the section after it");
    expect(saved.text).not.toContain("a part of the document a save cannot change");
    expect(pages(file)).toEqual(BEFORE);
  });

  it("its header is not lost to the last section's own when the break after it goes too", async () => {
    // The second part has nothing in it and no header of its own; the last one has.
    const file = wordFileWithParts(
      "Survey.docx",
      `${para("Soil survey")}${ends(ref("header", "rIdH1"))}${ends()}${para("Pits dug.")}${last(ref("header", "rIdH3"))}`,
      PARTS,
    );
    await runAo(["open", file], {});
    without(file, [], [0, 1]);
    const saved = await runAo(["save", file], {});
    expect(pages(file).map((p) => p[0])).toEqual(["Cover", "Annex"]);
    expect(saved.exit).toBe(1);
  });

  it("goes on past the next break that goes too, to a section with no header of its own", async () => {
    const file = wordFileWithParts(
      "Survey.docx",
      `${para("Soil survey")}${ends(ref("header", "rIdH1"))}${para("Clay lies under loam.")}${ends()}${para("Pits dug.")}${last()}`,
      PARTS,
    );
    await runAo(["open", file], {});
    without(file, [], [0, 1]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(pages(file)).toEqual([["Cover", ""]]);
  });

  it("goes once the next section shows its header, as the refusal said to write", async () => {
    const file = own();
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) => (l.includes("end of the document") ? l.replace("own header", "header as the section before") : l)),
    );
    const linked = await runAo(["save", file], {});
    expect(linked.exit, linked.text).toBe(0);
    without(file, [], [0]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(pages(file)).toEqual([["Cover", ""]]);
  });
});
