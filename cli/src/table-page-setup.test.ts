// A new table and a new page setup in one save: rows written at a new file's first line, as a sheet of labels is
// begun, save in the save that turns its Letter page to A4, and the table keeps its share of the new text width.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

describe("a new file's first table beside a new page setup", () => {
  for (const track of [false, true]) {
    it(`saves both in one save${track ? ", tracked" : ""}`, async () => {
      const file = written("Badges.docx", new Uint8Array());
      rmSync(file);
      expect((await runAo(["new", file], {})).exit).toBe(0);
      editBody(file, () => [
        "| Odo Pelt | Desk 4 |",
        "| Ben Ode | Desk 5 |",
        "[A4 portrait · margins 36 pt] ⟦end of the document⟧",
      ]);
      const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(out.text).not.toMatch(/Not saved|Not written|one place at once/u);
      expect(out.exit).toBe(0);
      const xml = mainXml(file);
      expect(xml).toMatch(/<w:pgSz w:w="11906" w:h="16838"\/>/u);
      expect(xml).toMatch(/<w:tbl>[\s\S]*Odo Pelt[\s\S]*Ben Ode[\s\S]*<\/w:tbl>/u);
    });
  }
});
