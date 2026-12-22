// A save with --close that leaves faults names each once in its answer: one its own receipt has just named is pointed
// to by the receipt's heading and its place, and one of an earlier save, which this receipt does not name, is said in
// full. The next close, where none is in sight, would say each in full, but closes, as they were handed over.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { edit } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para, put } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, { PATH: "" });
/** What a save with --close adds to its receipt, and the receipt. */
async function closing(file: string): Promise<{ readonly receipt: string; readonly end: string[] }> {
  const { exit, text } = await ao("save", file, "--close");
  expect(exit).toBe(1);
  const at = text.indexOf("Not closed yet: ");
  expect(at).toBeGreaterThan(0);
  return { receipt: text.slice(0, at), end: text.slice(at).split("\n") };
}
const last = (name: string): string =>
  `Mend them and save, or run ao close "${name}" again, which closes it as it is, and say in your reply why one stays.`;

const LONG = "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays";

describe("a save with --close that leaves faults", () => {
  it("points to those its receipt names in a workbook, and says one of an earlier save in full", async () => {
    const s = new XSheet("Hives");
    s.cols.push({ min: 1, max: 1, width: 14 }, { min: 2, max: 5, width: 10 });
    s.line(1, 1, [{ v: "Hive" }, { v: "Jars" }, { v: "Price" }]);
    s.line(2, 1, [{ v: "Alder" }, { v: 10 }, { v: 4 }]);
    const file = bookFile("Honey.xlsx", [s]);
    await ao("open", file);
    const sheet = join(`${file}.ao`, "sheets/Hives.md");
    const type = (...cells: string[]): void => writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells.join("\n")}\n`);
    type("E2: =B2/D2");
    await ao("save", file);
    type("E3: =C2/D3", "A9: Jars returned by the shop in Port Lorne", "B9: 7");
    const { receipt, end } = await closing(file);
    expect(receipt).toContain("Cells that now show an error: Hives!E3 #DIV/0!");
    expect(receipt).toContain("Cut off in print now:\n- Hives column A: A9, ");
    expect(end).toEqual([
      "Not closed yet: Honey.xlsx still has 3 faults that saves of this work left in it:",
      '- above, under "Cells that now show an error": sheet "Hives", E3',
      '- above, under "Cut off in print now": sheet "Hives", A9',
      '- sheet "Hives", E2: shows #DIV/0! in place of a value, as Hives!D2 is empty. In sheets/Hives.md fill Hives!D2, or mend the formula of E2, `=B2/D2`.',
      last("Honey.xlsx"),
    ]);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("points to a deck's under the receipt's last list", async () => {
    const pieces = [titleOf("Lorries"), boxOf("Upper", 2, "Lorries by month"), boxOf("Lower", 4, "Counted at the gate")];
    const file = written("Quay.pptx", smallDeck("Quay", [{ layout: "Title Only", pieces }]));
    await ao("open", file);
    edit(file, 1, /Lorries by month$/u, (l) => l.replace("Lorries by month", `${LONG}, ${LONG}`));
    edit(file, 1, /Counted at the gate$/u, (l) => l.replace("Counted at the gate", `${LONG}, ${LONG}`));
    const { end } = await closing(file);
    expect(end).toEqual([
      "Not closed yet: Quay.pptx still has 2 faults that saves of this work left in it:",
      '- above, under "Faults new since ao open that the file still has": slide 1, text box "The ferry carried fewer lorries than th…"; slide 1, text box "The ferry carried fewer lorries than th…"',
      last("Quay.pptx"),
    ]);
  });

  it("points to a Word file's, whose lines stand under no heading", async () => {
    const texts = ["Samples close on 14 May 2032.", "The yard takes no sample after 14 May 2032.", "Bring gloves."];
    const file = wordFile("Peat survey.docx", texts.map(para).join(""), para("Peat survey, until 14 May 2032"));
    await ao("open", file);
    editBody(file, put("14 May 2032", "28 May 2032"));
    const { receipt, end } = await closing(file);
    expect(receipt).toContain("still stands in header-footer.md");
    expect(end).toEqual([
      "Not closed yet: Peat survey.docx still has 1 fault that saves of this work left in it:",
      '- above: header-footer.md line 1 ("Peat survey, until 14 May 2032")',
      'Mend it and save, or run ao close "Peat survey.docx" again, which closes it as it is, and say in your reply why it stays.',
    ]);
  });
});
