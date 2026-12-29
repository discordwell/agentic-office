// A table's rows typed in a Word file's text as Markdown or as they read, with the line of dashes under the header or with
// no bar at their ends: the save makes them the table's rows. Two lines alike may be words that hold a |, so they stay
// words, and the save says how a row is typed.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { newFile } from "./testing/new-file.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** The saved Word file's paragraphs and tables, a table as [cells / rows]. */
const flow = (file: string): string[] => flowOf(mainXml(file)).filter((s) => s !== "");

async function word(...lines: string[]) {
  const file = await newFile("Tarring.docx", ["Tarring by the quarter", ...lines]);
  return { file, ...(await runAo(["save", file], {})) };
}

it("rows typed as Markdown, with no bar at their ends, or bare under a standing table are a table's rows, and the line of dashes sets how its columns stand", async () => {
  const TABLE = "[Boat | Tar | Cost / Coble | 3 | 15 / Punt | 4 | 18]";
  const dashed = await word("| Boat | Tar | Cost |", "|---|:---:|---:|", "| Coble | 3 | 15 |", "Punt | 4 | 18", "Paid in spring.");
  expect([dashed.exit, flow(dashed.file), mainXml(dashed.file).match(/<w:jc w:val="center"\/>/gu)?.length]).toEqual([0, ["Tarring by the quarter", TABLE, "Paid in spring."], 3]);
  const three = await word("Boat | Tar | Cost", "Coble | 3 | 15", "Punt | 4 | 18");
  expect([three.exit, flow(three.file), three.text.match(/read as a table's rows/gu)?.length]).toEqual([0, ["Tarring by the quarter", TABLE], 1]);
  for (const row of ["Dory | 2 | 11 |", "| Skiff | 5 | 20"]) {
    editBody(three.file, (ls) => {
      const last = ls.findLastIndex((l) => /^\{\w+\} \| /u.test(l));
      return [...ls.slice(0, last + 1), row, ...ls.slice(last + 1)];
    });
    expect((await runAo(["save", three.file], {})).exit).toBe(0);
  }
  expect(flow(three.file)).toEqual(["Tarring by the quarter", `${TABLE.slice(0, -1)} / Dory | 2 | 11 / Skiff | 5 | 20]`]);
});

it("two lines alike with a bar stay words, which the save says, and one line or lines of other lengths stay without a word", async () => {
  const two = await word("12 Thole Row | Fenmouth", "0113 496 0000 | boats@example.com", "Open all year.");
  expect([two.exit, flow(two.file).slice(1, 3), two.text.includes("lines 2 to 3 stand as words with | in them")]).toEqual([0, ["12 Thole Row | Fenmouth", "0113 496 0000 | boats@example.com"], true]);
  const one = await word("Fenmouth | Boat office", "Open all year.", "- Tar | pitch", "- Rope | twine", "- Oars | sails");
  expect([one.exit, flow(one.file).includes("Fenmouth | Boat office"), /table's rows|stand as words/u.test(one.text)]).toEqual([0, true, false]);
});
