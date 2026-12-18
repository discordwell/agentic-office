// A clause number typed on a new line goes on from the numbered line above it, a heading or an item the document's
// own list numbers, and becomes the next level of that list: "B1.1" under a heading numbered B1 is at the level below
// it, the headings after it keep their numbers, and a level the list's definition lacks, or that no line shows, is
// made in the typed form with the indent of the level above. A number that does not go on is refused, naming the one
// that does, and a number the saved file would give otherwise is refused with the number it gives.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { partText, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const t = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const para = (s: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${t(s)}</w:p>`;
const num = (id: number, lvl: number): string =>
  `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${id}"/></w:numPr>`;
const lvl = (k: number, fmt: string, text: string, left: number, hanging: number): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hanging}"/></w:pPr></w:lvl>`;

/**
 * A made-up site manual: sections numbered 1, 1.1 and appendices "Appendix A" with headings A1, A2, each list of two
 * levels; `more`: levels the appendices' definition also has, which no line shows.
 */
function manual(more = ""): string {
  const body = [
    para("Moorgate Lofts site manual", '<w:pStyle w:val="Title"/>'),
    para("Getting in", `<w:pStyle w:val="Heading1"/>${num(7, 0)}`),
    para("Sign in at the gate hut before you go up.", num(7, 1)),
    para("Wear boots on every floor.", num(7, 1)),
    para("Lifting gear", `<w:pStyle w:val="Heading1"/>${num(8, 0)}`),
    para("Hoists", `<w:pStyle w:val="Heading2"/>${num(8, 1)}`),
    para("The hoist is checked each Monday."),
    para("Ladders", `<w:pStyle w:val="Heading2"/>${num(8, 1)}`),
    para("Ladders are tied at the top."),
  ].join("");
  return wordMadeFile("Moorgate manual.docx", body, {
    numbering: {
      abstracts:
        `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${lvl(0, "decimal", "%1", 0, 0)}${lvl(1, "decimal", "%1.%2", 567, 567)}</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="8"><w:multiLevelType w:val="multilevel"/>${lvl(0, "upperLetter", "Appendix %1", 0, 0)}${lvl(1, "decimal", "%1%2", 567, 567)}${more}</w:abstractNum>`,
      nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num><w:num w:numId="8"><w:abstractNumId w:val="8"/></w:num>',
    },
  });
}

/** The body's lines with their anchors off, the ↳ lines and the page setup left out. */
const shown = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{[0-9a-z]{6}\} /u.test(l))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

/** Each numbered paragraph's first words, list and level. */
const numbered = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].flatMap((m) => {
    const id = /<w:numId w:val="(\d+)"/u.exec(m[0])?.[1];
    const words = [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((x) => x[1]).join("");
    return id === undefined
      ? []
      : [`${id}/${/<w:ilvl w:val="(\d+)"/u.exec(m[0])?.[1] ?? "0"} ${words}`];
  });

/** A level of definition 8 as written: its format, its text and its indent. */
function level8(file: string, k: number): string {
  const def = /<w:abstractNum w:abstractNumId="8">[\s\S]*?<\/w:abstractNum>/u.exec(
    partText(file, "/word/numbering.xml"),
  )?.[0];
  const l = new RegExp(`<w:lvl w:ilvl="${k}">[\\s\\S]*?</w:lvl>`, "u").exec(def ?? "")?.[0] ?? "";
  const v = (name: string): string =>
    new RegExp(`<w:${name} w:val="([^"]*)"`, "u").exec(l)?.[1] ?? "none";
  const ind = /<w:ind w:left="(\d+)" w:hanging="(\d+)"/u.exec(l);
  return `${v("numFmt")} ${v("lvlText")} ${ind?.[1] ?? "-"}/${ind?.[2] ?? "-"}`;
}

const APPENDIX = [
  "# Callers",
  "## Minders",
  "  - B1.1 Every visitor is escorted by a member of staff.",
  "  - B1.2 Minders carry a radio.",
  "## No lenses",
  "  - B2.1 Nobody films the yard.",
];

describe("clause numbers typed under a heading the document's list numbers", () => {
  for (const flags of [[], ["--track"]])
    it(`join that list one level down, under new headings it numbers too (${flags.join("") || "direct"})`, async () => {
      const file = manual();
      await runAo(["open", file, ...flags], {});
      editBody(file, inserted("Ladders are tied at the top.", ...APPENDIX));
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(shown(file).slice(-6)).toEqual([
        "# ⟨Appendix B⟩ Callers",
        "## ⟨B1⟩ Minders",
        "    - ⟨B1.1⟩ Every visitor is escorted by a member of staff.",
        "    - ⟨B1.2⟩ Minders carry a radio.",
        "## ⟨B2⟩ No lenses",
        "    - ⟨B2.1⟩ Nobody films the yard.",
      ]);
      expect(numbered(file).slice(-6)).toEqual([
        "8/0 Callers",
        "8/1 Minders",
        "8/2 Every visitor is escorted by a member of staff.",
        "8/2 Minders carry a radio.",
        "8/1 No lenses",
        "8/2 Nobody films the yard.",
      ]);
      // The level the definition lacked numbers as typed, at the indent of the level above.
      expect(level8(file, 2)).toBe("decimal %1%2.%3 567/567");
    });

  it("written one level in, with a clause under a clause, take the same levels", async () => {
    const file = manual();
    await runAo(["open", file], {});
    editBody(
      file,
      inserted(
        "Ladders are tied at the top.",
        "# Callers",
        "## Minders",
        "- B1.1 Every visitor is escorted by a member of staff.",
        "- B1.2 Minders carry a radio.",
        "    - B1.2.1 The radio is on channel two.",
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file).slice(-3)).toEqual([
      "    - ⟨B1.1⟩ Every visitor is escorted by a member of staff.",
      "    - ⟨B1.2⟩ Minders carry a radio.",
      "      - ⟨B1.2.1⟩ The radio is on channel two.",
    ]);
    expect([level8(file, 2), level8(file, 3)]).toEqual([
      "decimal %1%2.%3 567/567",
      "decimal %1%2.%3.%4 567/567",
    ]);
  });

  for (const flags of [[], ["--track"]])
    it(`under a heading the document has go one level below it, and the headings after keep their numbers (${flags.join("") || "direct"})`, async () => {
      const file = manual();
      await runAo(["open", file, ...flags], {});
      editBody(
        file,
        inserted(
          "Hoists",
          "  - A1.1 The hoist carries no passengers.",
          "  - A1.2 Loads are tied down.",
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(shown(file).slice(-6)).toEqual([
        "## ⟨A1⟩ Hoists",
        "    - ⟨A1.1⟩ The hoist carries no passengers.",
        "    - ⟨A1.2⟩ Loads are tied down.",
        "The hoist is checked each Monday.",
        "## ⟨A2⟩ Ladders",
        "Ladders are tied at the top.",
      ]);
    });

  it("take the typed form at a level the definition has but no line shows, keeping its indent", async () => {
    const file = manual(lvl(2, "lowerLetter", "(%3)", 1134, 567));
    await runAo(["open", file], {});
    editBody(file, inserted("Hoists", "  - A1.1 The hoist carries no passengers."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file)).toContain("    - ⟨A1.1⟩ The hoist carries no passengers.");
    expect(level8(file, 2)).toBe("decimal %1%2.%3 1134/567");
  });

  it("under an item of the document's list make the level below it", async () => {
    const file = manual();
    await runAo(["open", file], {});
    editBody(file, inserted("Sign in at the gate hut", "    - 1.1.1 Show a pass at the hut."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file).slice(2, 5)).toEqual([
      "  - ⟨1.1⟩ Sign in at the gate hut before you go up.",
      "    - ⟨1.1.1⟩ Show a pass at the hut.",
      "  - ⟨1.2⟩ Wear boots on every floor.",
    ]);
  });
});

describe("a clause number that does not go on from the numbered line above it", () => {
  const refused = async (after: string, lines: readonly string[]): Promise<string> => {
    const file = manual();
    await runAo(["open", file], {});
    editBody(file, inserted(after, ...lines));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(numbered(file)).toHaveLength(6);
    return saved.text;
  };

  it("is refused, naming the number that goes on from the heading above", async () => {
    expect(await refused("Hoists", ["  - A2.1 The hoist carries no passengers."])).toContain(
      "A2.1 does not follow A1 above it: write A1.1 here.",
    );
  });

  it("under a new heading is refused unless it is that heading's first clause", async () => {
    expect(
      await refused("Ladders are tied at the top.", [
        "# Callers",
        "## Minders",
        "- B1.2 Every visitor is escorted.",
      ]),
    ).toContain("write B1.1 here");
  });

  it("is refused with the number the saved file would give it", async () => {
    expect(
      await refused("Ladders are tied at the top.", [
        "# Callers",
        "## Minders",
        "- C1.1 Every visitor is escorted.",
      ]),
    ).toContain("C1.1 would read ⟨B1.1⟩ once saved");
  });
});
