// A book.md line that would add a sheet, refused for a word no sheet line takes, names that word; the new sheet's
// own file and every line whose formula reads the sheet say they wait for that book.md line, and the other lines of
// the save are written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** One sheet, "Oars", of oarsmen and their strokes. */
function eights(): Uint8Array {
  const s = new XSheet("Oars");
  s.line(1, 1, [{ v: "Oarsman" }, { v: "Strokes" }]);
  s.line(2, 1, [{ v: "bow" }, { v: 340 }]);
  s.line(3, 1, [{ v: "stroke" }, { v: 410 }]);
  return writeXlsx({ title: "Eights", sheets: [s], names: [], date1904: false });
}

it("says the new sheet's file and lines reading it wait for its refused book.md line", async () => {
  const file = written("Eights.xlsx", eights());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const book = join(`${file}.ao`, "book.md");
  const lines = readFileSync(book, "utf8").trimEnd().split("\n");
  const n = lines.filter((l) => /^\d+\. /u.test(l)).length;
  writeFileSync(book, [...lines, `${n + 1}. Knobs · prints one page wide`].join("\n") + "\n");
  writeFileSync(join(`${file}.ao`, "sheets", "Knobs.md"), "A1: Rate\nB1: 1.5\n");
  const oars = join(`${file}.ao`, "sheets", "Oars.md");
  const more = "C1: Tally\nC2:C3: =B2*Knobs!$B$1\nD1: Thwart\n";
  writeFileSync(oars, `${readFileSync(oars, "utf8").trimEnd()}\n${more}`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const list = saved.text.split("Not written, to fix:\n")[1]?.split(/\n(?!- )/u)[0];
  const refused = list?.split("\n") ?? [];
  const at = `book.md line ${String(lines.length + 1)}`;
  expect({
    exit: saved.exit,
    word: refused.some((l) => l.includes(`"prints one page wide" is no word of a sheet's line`)),
    sheet: refused.some((l) => l.startsWith("- sheets/Knobs.md") && l.includes(`waits for ${at}`)),
    reads: refused.some((l) => l.includes("C2:C3") && l.includes(`waits for ${at}`)),
    written: ["C1 (empty) → Tally", "D1 (empty) → Thwart"].every((w) => saved.text.includes(w)),
  }).toEqual({ exit: 1, word: true, sheet: true, reads: true, written: true });
});
