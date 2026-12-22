// A table's gutter, the room between its columns' words: gutter N pt on its line gives each cell a left and a right
// margin half of it, the table's own (w:tblCellMar), so two things side by side do not touch. A new table's line takes
// it in the save that makes the table; the line reads it back; changed or taken off an old table's line, the save sets
// the margins again or takes them off, directly and tracked as a change of the table's properties.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const ROWS = [
  "| # Tarnwick launch | # Navette de Tarnwick |",
  "| Sails at noon. | Appareille à midi. |",
];

async function made(look: string, track: boolean) {
  const file = written("Tarnwick.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [`[${look}] ⟦table⟧`, ...ROWS, ...ls.filter((l) => l.includes(END))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The table's own w:tblCellMar, as markup, from its live w:tblPr (not a tracked change's old one). */
const margins = (file: string): string => {
  const live = mainXml(file).replace(/<w:tblPrChange\b[\s\S]*?<\/w:tblPrChange>/gu, "");
  const props = /<w:tblPr>([\s\S]*?)<\/w:tblPr>/u.exec(live)?.[1] ?? "";
  return /<w:tblCellMar>[\s\S]*?<\/w:tblCellMar>/u.exec(props)?.[0] ?? "";
};
/** Left and right margins of `twips` each, in w:tblCellMar's order (ECMA-376 17.4.42), top and bottom as they were. */
const sides = (twips: number): RegExp => {
  const side = (name: string): string => `<w:${name} w:w="${twips}" w:type="dxa"/>`;
  return new RegExp(`${side("left")}(?:<w:bottom [^>]*>)?${side("right")}`, "u");
};
const tableLine = (file: string): string => bodyLines(file).find((l) => l.includes("⟦table")) ?? "";

describe("a table's gutter", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`on a new table's line gives its cells side margins half of it each${how}`, async () => {
      const { file, out } = await made("no lines · widths 200 pt, 200 pt · gutter 24 pt", track);
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      expect(margins(file)).toMatch(sides(240));
      expect(out.text).toContain(
        "it took from its ⟦table⟧ line: no lines · widths 200 pt, 200 pt · gutter 24 pt",
      );
      expect(tableLine(file)).toMatch(/\[rows not split · (?:no lines · )?gutter 24 pt · widths 200 pt, 200 pt\] ⟦table · 2 rows/u);
    });

    it(`changed or taken off an old table's line sets its side margins again${how}`, async () => {
      const { file } = await made("no lines · widths 200 pt, 200 pt · gutter 24 pt", false);
      editBody(file, (ls) => ls.map((l) => l.replace("gutter 24 pt", "gutter 36 pt")));
      const wider = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(wider.text).toContain("table set: gutter 36 pt between its columns' words");
      expect(margins(file)).toMatch(sides(360));
      if (track) expect(mainXml(file)).toMatch(/<w:tblPrChange\b[\s\S]*?w:w="240"/u);
      expect(tableLine(file)).toMatch(/\[rows not split · (?:no lines · )?gutter 36 pt · widths 200 pt, 200 pt\]/u);
      editBody(file, (ls) => ls.map((l) => l.replace("gutter 36 pt · ", "")));
      const off = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(off.text).not.toMatch(/Not saved|Not written|fonts change/u);
      expect(margins(file)).not.toMatch(/<w:(?:left|right)\b/u);
      expect(tableLine(file)).not.toMatch(/gutter/u);
    });
  }
});
