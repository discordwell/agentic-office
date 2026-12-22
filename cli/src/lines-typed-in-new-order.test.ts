// A table's rows and a page's lines typed again in another order with no anchors stand in that order once saved, as
// lines moved with their anchors do. The save took each for the paragraph whose words it has and called the file
// already so, the old order left standing; with a line reworded among them it wrote nothing at all.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { allDecided } from "./testing/all-decided.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const ROWS = [
  ["Jar", "Seed"],
  ["Shelf one", "Barley"],
  ["Shelf two", "Clover"],
  ["Shelf three", "Fennel"],
  ["Shelf four", "Millet"],
];

function store(): string {
  const rows = ROWS.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("");
  return wordFile(
    "Seed store.docx",
    [
      para("The jars are listed by shelf."),
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`,
      para("The door is locked at dusk."),
      para("A lamp hangs by the scales."),
      para("Labels are written in pencil."),
      para("Signed by the keeper."),
    ].join(""),
  );
}

const bare = (l: string): string => l.replace(/^\{\w{6}\} ?/u, "");
/** The lines that hold these words, typed in this order at the first one's place with no anchors. */
const retyped = (words: readonly string[], change = (l: string): string => l) => (ls: string[]): string[] => {
  const at = ls.findIndex((l) => words.some((w) => l.includes(w)));
  const moved = words.map((w) => change(bare(ls.find((l) => l.includes(w)) as string)));
  const rest = ls.map((l, k) => (words.some((w) => l.includes(w)) ? null : { l, k }));
  return rest.flatMap((x, k) => [...(k === at ? moved : []), ...(x === null ? [] : [x.l])]);
};
/** The words of the file's paragraphs in order, its changes accepted or, with "reject", rejected. */
const words = (file: string, how: "accept" | "reject" = "accept"): string[] =>
  [...allDecided(file, how).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) => m[0].replace(/<[^>]+>/gu, ""));
const LINES = ["The door is locked at dusk.", "A lamp hangs by the scales.", "Labels are written in pencil."];

describe.each([[[] as string[]], [["--track"]]])("lines typed in another order with no anchors, saved with %j", (flags) => {
  it("puts a table's rows in the order typed", async () => {
    const file = store();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, retyped(["Millet", "Fennel", "Clover", "Barley"]));
    const { exit, text } = await runAo(["save", file, ...flags], {});
    expect(exit, text).toBe(0);
    expect(text).not.toContain("no change was needed");
    if (flags.length > 0) expect(words(file, "reject").slice(1, 11)).toEqual(ROWS.flat());
    expect(words(file).slice(1, 11)).toEqual([0, 4, 3, 2, 1].flatMap((k) => ROWS[k] as string[]));
    const shown = bodyLines(file).filter((l) => /^\{\w{6}\} \| Shelf/u.test(l));
    expect(shown).toHaveLength(4);
    expect(shown.at(-1)).toContain("Barley");
  });

  it("puts a page's lines in the order typed, a reworded one too", async () => {
    const file = store();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const order = [LINES[2], LINES[0], LINES[1]] as string[];
    editBody(file, retyped(order, (l) => l.replace("at dusk", "at nine")));
    const { exit, text } = await runAo(["save", file, ...flags], {});
    expect(exit, text).toBe(0);
    expect(words(file).slice(11, 14)).toEqual([
      "Labels are written in pencil.",
      "The door is locked at nine.",
      "A lamp hangs by the scales.",
    ]);
  });
});
