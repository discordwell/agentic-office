// ao check on notes of cells whose box ends before their words do: openpyxl gives every note of a workbook that it saves
// a box of one size, whatever a person had made of it.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";

afterEach(removeCopies);

const LONG = "The rate of this boat was agreed with the parish in March and holds until the end of October. After that the winter rate holds, which is a third less, and nobody is charged for the days of the regatta. Write down who said so, and when.";
const VML = "/xl/drawings/vmlDrawing1.vml" as PartName;
const BOX = "width:108pt;height:59.25pt";

/** Sheet "Rates" with a note on B2, in a box of 144 by 79 pixels or in `box`. */
function rates(note: string | null, box = BOX): string {
  const s = new XSheet("Rates");
  s.line(1, 1, ["Boat", "Rate"].map((v) => ({ v, s: { font: { bold: true } } })));
  s.line(2, 1, [{ v: "Tern" }, { v: 35 }]);
  if (note === null) return bookFile("Rates.xlsx", [s]);
  s.notes.push({ ref: "B2", author: "Ines Ode", text: note });
  const file = bookFile("Rates.xlsx", [s]);
  const doc = packageOf(file);
  const drawn = replaceParts(doc, [{ part: VML, bytes: new TextEncoder().encode(textOf(doc, VML).replace(BOX, box)) }]);
  if (!drawn.ok) throw new Error(drawn.refusal.detail);
  return written("Rates.xlsx", savePackage(drawn.doc));
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("pixels"));
}

it("names a note whose box a save made smaller than its words, and a long new one in the box of every note", async () => {
  expect(await said(rates(LONG), rates(LONG, "width:315pt;height:165pt"))).toEqual([
    '- sheet "Rates", B2: the note shows in a box of 144 by 79 pixels, which ends before its words do, where it had 420 by 220. Give it a box that holds it before the save (openpyxl: comment.width, comment.height = 420, 220), as openpyxl reads no note\'s box.',
  ]);
  expect(await said(rates(LONG), rates(null))).toEqual([expect.stringMatching(/B2: the note shows in a box of 144 by 79 pixels, which ends before its words do\. Give it a box that holds it before the save \(openpyxl: comment\.width, comment\.height = 300, \d+\)\.$/u)]);
});

it("says nothing of a note that fits, or that its box cut off before", async () => {
  expect(await said(rates("Agreed in March."), rates("Agreed in March.", "width:315pt;height:165pt"))).toEqual([]);
  expect(await said(rates(LONG, "width:315pt;height:165pt"), rates(null))).toEqual([]);
  expect(await said(rates(LONG), rates(LONG))).toEqual([]);
});
