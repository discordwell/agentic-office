// Rows written with no anchors under a new table's line are that new table's rows, though their words are an old
// table's: the old table, whose own line and rows are gone from the body, is deleted, and the new one is made with
// the look its line asks for, directly and tracked.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";

const tables = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
const grid = (xml: string): string[] =>
  [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1] ?? "");

const FIRST = ["[Title] Tirrow Walks", "# Times", "| Day | Start |", "| Monday | Dawn |", "Sign it."];
/** The body written again with no anchors: each half beside its other language, the old table's rows widened. */
const AGAIN = [
  "[no lines · widths 200 pt, 200 pt]",
  "| [Title] Tirrow Walks | [Title] Marches de Tirrow |",
  "| # Times | # Horaires |",
  "",
  "[widths 100 pt, 100 pt, 100 pt, 100 pt] ⟦table⟧",
  "| Day | Start | Jour | Début |",
  "| Monday | Dawn | lundi | aube |",
  "",
  "[no lines · widths 200 pt, 200 pt]",
  "| Sign it. | Signez. |",
];

describe("rows with an old table's words under a new table's line", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`make the new table, and the old table whose lines are gone is deleted${how}`, async () => {
      const file = written("Walks.docx", new Uint8Array());
      rmSync(file);
      expect((await runAo(["new", file], {})).exit).toBe(0);
      editBody(file, (ls) => [...FIRST, ...ls.filter((l) => l.includes(END))]);
      expect((await runAo(["save", file], {})).exit).toBe(0);
      editBody(file, (ls) => [...AGAIN, ...ls.filter((l) => l.includes(END))]);
      const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(out.text).not.toMatch(/Not saved|Not written|column \d added/u);
      expect(out.exit).toBe(0);
      const all = tables(file);
      const live = track ? all.filter((t) => !/<w:del\b/u.test(t)) : all;
      expect(live).toHaveLength(3);
      expect(grid(live[1] ?? "")).toEqual(["2000", "2000", "2000", "2000"]);
      expect(live[1]).toMatch(/Jour/u);
    });
  }
});
