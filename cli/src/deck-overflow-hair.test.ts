// Bullets that fill their placeholder to within ao's measuring error, with clear slide under the box, draw whole on
// the page: ao's fit lays them a hair past the box's text area, yet the folder puts no overflow ⚑ on them and a save
// counts no fault to answer. One more bullet runs past the box onto the slide number: that overflow keeps its ⚑ and
// is counted.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BULLETS = [
  "  • Gantry refit starts in May 2031, led by Brenna Valk",
  "  • From 1 March 2031, Netting and Rigging become one crew, Rope Works, under Corvin Ashdale",
  "  • From 1 March 2031, Hoists move from Yard Supply to Gantry Works",
  "  • Tobiah Grieve leaves on 30 June 2031; from July, Wrenna Isby covers Yard Supply while we recruit",
  "    • Wrenna Isby keeps the shift rota and the hoist keys until a new head of Yard Supply starts in the autumn",
  "  • New review board for gantry schemes from March, chaired by Tobiah Grieve until 30 June; chair after that to be named",
];

/** A new deck given a Title and Content slide 2 of `bullets`, saved: its content line, the ⚑ under it, the receipt. */
async function saved(bullets: readonly string[]) {
  const file = written("Gantry moves.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = ['# slide · layout "Title and Content"', "title: What moves in 2031", "content:"];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), [...slide, ...bullets, ""].join("\n"));
  const receipt = (await ao("save", file)).text;
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = lines.findIndex((l) => /^\{\w+\} content · /u.test(l));
  const under = lines.slice(at + 1);
  const end = under.findIndex((l) => !l.startsWith("  ⚑"));
  return { line: lines[at] ?? "", flags: under.slice(0, end), receipt };
}

it("puts no overflow ⚑ on bullets a hair past their box's text area, over clear slide", async () => {
  const { line, flags, receipt } = await saved(BULLETS);
  expect(line).not.toContain("fits");
  expect(flags.filter((f) => f.includes("overflow"))).toEqual([]);
  expect(receipt).toContain("No overflow, overlap or edge fault new since ao open is left in the file");
});

it("keeps the ⚑ and the fault of bullets that run past their box onto the slide number", async () => {
  const more = "  • Winch checks move to the first week of each month from April 2031";
  const { flags, receipt } = await saved([BULLETS[0] ?? "", more, ...BULLETS.slice(1)]);
  expect(flags).toContainEqual(expect.stringMatching(/^ {2}⚑ overflows by 0\.\d\d in \(needs /u));
  const faults = receipt.slice(receipt.indexOf("Faults new since ao open"));
  expect(faults).toMatch(/\n- slides\/02-\w+\.md line \d+ \{\w+\} content: ⚑ overflows by 0\.\d\d in/u);
});
