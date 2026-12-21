// A table's ⟦table · 4 rows × 2 columns · header row · …⟧ takes the words ao prints in it: a count typed right for the
// rows the table now has asks for nothing, a wrong one is answered with the count its rows give, and "header row"
// typed or taken off sets the first row to repeat or not. Its counts, merged cells and header row are its rows', so a
// tag left as it was holds back no change of a row.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const row = (cells: readonly string[], head = false): string =>
  `<w:tr>${head ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${cells.map(cell).join("")}</w:tr>`;
const ROWS = [
  ["Marble", "Kilos"],
  ["Pumice", "12"],
  ["Gypsum", "7"],
  ["Talc", "30"],
];
const body = (head: boolean): string =>
  `<w:p><w:r><w:t>What each jar holds.</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${ROWS.map((r, k) => row(r, head && k === 0)).join("")}</w:tbl><w:p><w:r><w:t>The jars stand in a row.</w:t></w:r></w:p>`;

/** The file opened, its body edited, and saved. */
async function saved(head: boolean, edit: (lines: string[]) => string[], open: string[] = []) {
  const file = wordFile("Powders.docx", body(head));
  await runAo(["open", file, ...open], {});
  editBody(file, edit);
  const out = await runAo(["save", file], {});
  const repeats = [...mainXml(file).matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((m) =>
    m[0].includes("<w:tblHeader/>"),
  );
  return { out, repeats, tag: bodyLines(file).find((l) => l.includes("⟦table")) ?? "" };
}
const swap =
  (from: string | RegExp, to: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => (l.includes("⟦table") ? l.replace(from, to) : l));
const without =
  (words: string) =>
  (lines: string[]): string[] =>
    lines.filter((l) => !l.includes(words));

describe("a table's ⟦table · …⟧ with the words ao prints in it", () => {
  it("takes the count its rows now have, and makes its first row repeat for header row", async () => {
    const r = await saved(false, (ls) =>
      swap("4 rows × 2 columns · ", "3 rows × 2 columns · header row · ")(
        without("| Gypsum |")(ls),
      ),
    );
    expect(r.out.text).not.toMatch(/Not saved|Not written/u);
    expect(r.out.exit).toBe(0);
    expect(r.out.text).toContain("first row repeats at the top of each page");
    expect(r.repeats).toEqual([true, false, false]);
    expect(r.tag).toContain("⟦table · 3 rows × 2 columns · header row · ");
  });

  it("stops the first row's repeating where header row is taken off", async () => {
    const r = await saved(true, swap(" · header row", ""));
    expect(r.out.text).not.toMatch(/Not saved|Not written/u);
    expect(r.out.exit).toBe(0);
    expect(r.repeats).toEqual([false, false, false, false]);
    expect(r.tag).not.toContain("header row");
  });

  it("tracks the header row it asks for in a tracked save", async () => {
    const r = await saved(false, swap("2 columns · ", "2 columns · header row · "), ["--track"]);
    expect(r.out.exit).toBe(0);
    expect(r.repeats).toEqual([true, false, false, false]);
    expect(heldCount(r.out.text)).toBe("1 tracked change (1 format change)");
  });

  it("answers a wrong count with the count the rows give, alone or beside a change", async () => {
    const alone = await saved(true, swap("4 rows", "6 rows"));
    expect(alone.out.text).toContain("4 rows × 2 columns");
    expect(alone.out.text).not.toContain("your edits are already as the file has them");
    expect(alone.tag).toContain("⟦table · 4 rows × 2 columns · ");
    const beside = await saved(true, (ls) => swap("4 rows", "6 rows")(without("| Gypsum |")(ls)));
    expect(beside.out.exit).toBe(0);
    expect(beside.out.text).toContain("3 rows × 2 columns");
  });

  it("gives the count the rows now have in the line to write in place of a refused one", async () => {
    const r = await saved(true, (ls) =>
      swap(/ · [^·]*⟧$/u, " · Light Grid⟧")(without("| Gypsum |")(ls)),
    );
    expect(r.out.text).toMatch(
      /write instead: \{\w{6}\} \[[^\]]*Light Grid\] ⟦table · 3 rows × 2 columns · header row · /u,
    );
  });

  it("holds back no row change where it was left as it was", async () => {
    const gone = await saved(true, without("| Kilos |"));
    expect(gone.out.text).not.toMatch(/Not saved|Not written/u);
    expect(gone.repeats).toEqual([false, false, false]);
    expect(gone.out.text).toContain("no row repeats now");
    const merged = await saved(true, (ls) => ls.map((l) => l.replace("| Gypsum |", "| ⟨merged above⟩ |")));
    expect(merged.out.text).not.toMatch(/Not saved|Not written/u);
    expect(merged.out.exit).toBe(0);
    expect(merged.tag).toContain("merged cells");
  });
});
