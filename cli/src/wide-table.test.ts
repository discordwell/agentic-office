// A save that leaves a Word table wider than its page's text says so at the table's line, with the table's width, the
// room the text has, how many of its columns fall off the page and the line to write that fits it; written so, the
// save says nothing more. A table a little past the margin, as Word's own stand out by their cells' padding, and one
// the file had so before the save are not named.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEADED = "Wider than its page, as saved:";
const HEAD = ["Coracle", "Half", "Whole", "Second", "Third", "Fourth", "Bond"];
const ROWS = [HEAD, ["Dunlin", "4", "14", "24", "40", "90", "100"], ["Grebe", "5", "15", "25", "41", "91", "101"]];
const line = (cells: readonly string[]): string => `| ${cells.join(" | ")} |`;

/** A new file (a Letter page, 468 pt of text between its margins) of one table with these columns' widths, saved. */
async function made(widths: readonly number[]) {
  const file = written("Coracles.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], {});
  editBody(file, (ls) => [
    "What a day afloat asks.",
    `[fixed columns · widths ${widths.map((w) => `${w} pt`).join(", ")}] ⟦table⟧`,
    ...ROWS.map((r) => line(r.slice(0, widths.length))),
    "",
    "Ask at the hut.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  return { file, out: await runAo(["save", file], {}) };
}
const wideLine = (text: string): string =>
  text.split("\n").find((l) => / pt wide where /u.test(l)) ?? "";

describe("a table wider than its page's text", () => {
  it("is named by the save with its width, the room and widths that fit, which then say nothing", async () => {
    const { file, out } = await made([140, 100, 100, 100, 100, 100, 100]);
    expect(out.text).toContain(HEADED);
    const at = bodyLines(file).findIndex((l) => l.includes("⟦table")) + 1;
    const said = wideLine(out.text);
    expect(said).toContain(`- body.md line ${at}: the table is 740 pt wide where the page's text is 468 pt`);
    expect(said).toContain("its last 2 columns run off the page");
    const fit = /\[(widths [^\]]+)\]/u.exec(said)?.[1] ?? "";
    const sum = [...fit.matchAll(/(\d+) pt/gu)].reduce((a, m) => a + Number(m[1]), 0);
    expect(sum).toBeLessThanOrEqual(468);
    expect(sum).toBeGreaterThan(450);
    editBody(file, (ls) => ls.map((l) => l.replace(/widths [^\]·]*pt(?=[\] ])/u, fit)));
    const again = await runAo(["save", file], {});
    expect(again.exit).toBe(0);
    expect(again.text).toContain("column widths");
    expect(again.text).not.toContain(HEADED);
  });

  it("is offered its section's page turned to landscape where that holds it as it is", async () => {
    const { file, out } = await made([150, 150, 150, 150]);
    expect(wideLine(out.text)).toContain(
      "or landscape in place of portrait on its section's line gives it 648 pt",
    );
    editBody(file, (ls) =>
      ls.map((l) => (l.includes("⟦end of the document⟧") ? l.replace("portrait", "landscape") : l)),
    );
    const again = await runAo(["save", file], {});
    expect(again.exit).toBe(0);
    expect(again.text).not.toContain(HEADED);
    expect((await made([117, 117, 117, 117])).out.text).not.toContain(HEADED);
  });

  it("is not named where it stands a little past the margins, or was so before the save", async () => {
    // Word's own table on an A4 page of one-inch margins, 9026 wide: its cells' padding, 108 each side, past the text.
    const grid = (widths: readonly number[], indent: number): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblInd w:w="${indent}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${ROWS.map((r) => `<w:tr>${widths.map((w, k) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${r[k]}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl><w:p><w:r><w:t>Ask at the hut.</w:t></w:r></w:p>`;
    const saved = async (body: string, edit: (l: string) => string) => {
      const file = wordFile("Coracles.docx", body);
      await runAo(["open", file], {});
      editBody(file, (ls) => ls.map(edit));
      return (await runAo(["save", file], {})).text;
    };
    const words = (l: string): string => l.replace("Ask at the hut.", "Ask at the boat hut.");
    const little = await saved(grid([4513, 4513], 0), (l) => l.replace("widths 226 pt, 226 pt", "widths 231 pt, 231 pt"));
    expect(little).toContain("column widths");
    expect(little).not.toContain(HEADED);
    const had = await saved(grid([5000, 5000, 4000], -108), words);
    expect(had).toContain("boat hut");
    expect(had).not.toContain(HEADED);
    const wider = await saved(grid([4513, 4513], 0), (l) => l.replace("widths 226 pt, 226 pt", "widths 300 pt, 300 pt"));
    expect(wideLine(wider)).toContain("is 600 pt wide where the page's text is 451 pt");
  });
});
