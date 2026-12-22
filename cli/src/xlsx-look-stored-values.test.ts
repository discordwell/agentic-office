// A workbook's look is drawn from the values its file stores, as a PDF of it is: an array's, a spill's, and those of
// functions LibreOffice lacks go to it as values, the whole book or one range of it, the file itself unchanged. A cell
// with no value stored that calls such a function is said to show #NAME? here alone. Seen through a stand-in soffice;
// xlsx-look-stored-values.harness.ts runs the real one.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { dowelBook } from "./testing/dowel-book.ts";
import { removeCopies, written } from "./testing/files.ts";
import { handed } from "./testing/handed.ts";
import { textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

async function looked(...args: readonly string[]) {
  const office = cannedSoffice([textPdf([{ lines: ["part count"] }])]);
  const file = written("Dowels.xlsx", dowelBook());
  const said = await runAo(["look", file, ...args], office.env);
  expect(said.exit, said.text).toBe(0);
  expect(new Uint8Array(readFileSync(file))).toEqual(dowelBook());
  return { text: said.text, sent: office.sent() };
}

it.each([
  ["the whole book", []],
  ["one range of it", ["--range", "A1:G11"]],
])("hands LibreOffice the stored values of arrays, spills and functions it lacks for %s", async (_, args) => {
  const { sent } = await looked(...args);
  expect(sent.length).toBe(1);
  expect(handed(sent[0])).toMatchObject({
    D2: "spindle",
    E2: "120",
    D3: "washer",
    E3: "200",
    G2: "41",
    G5: "164",
    B7: "spindlecotter",
    B8: "#N/A",
    B11: "=SUM(B2:B5)",
  });
});

it("says which function the renderer lacks where a cell that calls it has no value stored", async () => {
  const { text } = await looked();
  expect(text).toContain('sheet "Dowels": 2 formula cells hold no stored value (B9, B10)');
  expect(text).toContain("the renderer has no XLOOKUP, so a cell that calls it, or reads one that does, shows #NAME? here and not in Excel");
});
