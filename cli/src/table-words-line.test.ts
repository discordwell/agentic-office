// A line of a table's look words in [ ] alone, directly above new rows, is that new table's line, as [ … ] ⟦table⟧
// is: the save gives the table that look in the save that makes it and says what it took, in a new file and in one
// that has tables, directly and tracked.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Kite day.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

const tables = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
const grid = (xml: string): string[] =>
  [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1] ?? "");
const ROWS = ["| Kite Day | Día de cometas |", "| Bring string. | Lleve hilo. |"];

describe("a line of table words above new rows", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`gives a new file's first table its widths and fixed columns${how}`, async () => {
      const lines = ["[fixed columns · widths 200 pt, 200 pt]", ...ROWS];
      const { file, out } = await savedNew(lines, track);
      expect(out.text).not.toMatch(/Not saved|Not written|paragraph style "fixed columns"/u);
      expect(out.exit).toBe(0);
      const [table] = tables(file);
      expect(table).toMatch(/<w:tblLayout w:type="fixed"\/>/u);
      expect(grid(table ?? "")).toEqual(["4000", "4000"]);
      expect(out.text).toContain(
        "it took from its ⟦table⟧ line: fixed columns · widths 200 pt, 200 pt",
      );
      expect(bodyLines(file)[0]).toMatch(
        /^\{\w{6}\} \[[^\]]*fixed columns · widths 200 pt, 200 pt\] ⟦table · 2 rows × 2 columns/u,
      );
    });
  }

  it("gives no lines and no header row to a table of moved lines above an old one", async () => {
    const { file } = await savedNew(
      ["Kite Day", "Bring string.", "| Day | Field |", "| Monday | North meadow |"],
      false,
    );
    editBody(file, (ls) => {
      const kept = ls.filter((l) => !/Kite Day|Bring string/u.test(l));
      return ["[no lines · no header row]", ...ROWS, "", ...kept];
    });
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|Not written|An empty line/u);
    expect(out.exit).toBe(0);
    const [made, old] = tables(file);
    expect(made).toMatch(/Kite Day/u);
    expect(made).not.toMatch(/w:val="single"/u);
    expect(made).not.toMatch(/<w:tblHeader\/>/u);
    expect(old).toMatch(/Monday/u);
    expect(out.text).toMatch(/it took from its ⟦table⟧ line: no lines · no header row/u);
  });
});
