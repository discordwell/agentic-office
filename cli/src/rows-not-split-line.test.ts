// A table whose rows stay whole on a page says so on its line, [rows not split], as it says header row and kept on one
// page: a reader tells it from a table whose rows may split, and taking the words off lets them split again.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[], whole: boolean): string =>
  `<w:tr>${whole ? "<w:trPr><w:cantSplit/></w:trPr>" : ""}${cells
    .map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`)
    .join("")}</w:tr>`;
/** A table of three rows, those named in `whole` kept from splitting. */
const table = (words: readonly string[], whole: readonly number[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${words
    .map((w, k) => row([w, `${w} shelf`], whole.includes(k)))
    .join("")}</w:tbl>`;

const looms = (first: readonly number[], second: readonly number[]): string =>
  wordFile(
    "Looms.docx",
    [
      para("The first room."),
      table(["Heddle", "Shuttle", "Bobbin"], first),
      para("The second room."),
      table(["Treadle", "Reed", "Temple"], second),
      para("Both rooms are locked at six."),
    ].join(""),
  );
const heads = (lines: readonly string[]): boolean[] =>
  lines.filter((l) => l.includes("⟦table")).map((l) => /\[[^\]]*\brows not split\b/u.test(l));
/** How many rows of each of the file's tables do not split. */
const whole = (file: string): number[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map(
    (t) => [...t[0].matchAll(/<w:cantSplit\/>/gu)].length,
  );

async function saved(file: string, edit: (l: string) => string, ...flags: string[]) {
  editBody(file, (ls) => ls.map(edit));
  const { exit, text } = await runAo(["save", file, ...flags], {});
  expect(exit, text).toBe(0);
  return text;
}

describe("a table's line", () => {
  it("shows rows not split where every row stays whole, and not where one may split", async () => {
    const file = looms([0, 1, 2], [0, 2]);
    await runAo(["open", file], {});
    expect(heads(bodyLines(file))).toEqual([true, false]);
  });

  it("shows the words a save took from it, and lets the rows split again without them", async () => {
    const file = looms([], []);
    await runAo(["open", file], {});
    let first = true;
    const text = await saved(file, (l) => {
      if (!first || !l.includes("⟦table")) return l;
      first = false;
      return l.replace(/^(\{\w+\} )(?:\[([^\]]*)\] )?/u, (_, a: string, b?: string) =>
        `${a}[${b === undefined ? "" : `${b} · `}rows not split] `,
      );
    });
    expect(text).toContain("table set: rows not split");
    expect([whole(file), heads(bodyLines(file))]).toEqual([[3, 0], [true, false]]);
    expect(heads(await reopenedLines(file))).toEqual([true, false]);
    const back = await saved(file, (l) =>
      l.replace(/ · rows not split\b|\brows not split · /u, "").replace("[rows not split] ", ""),
    );
    expect(back).toContain("table set: rows may split across pages");
    expect([whole(file), heads(bodyLines(file))]).toEqual([[0, 0], [false, false]]);
  });
});
