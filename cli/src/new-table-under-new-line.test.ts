// A table typed under a line of an earlier tracked save, above another table: the empty paragraph Word needs between the
// two tables is an insertion of the save's own, so Reject All takes it with the rest.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { wordFile } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const cell = (t: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${par(run(t))}</w:tc>`;
const HOURS =
  '<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' +
  `<w:tr>${cell("Day")}${cell("Hours")}</w:tr><w:tr>${cell("Monday")}${cell("4")}</w:tr></w:tbl>`;

it("leaves nothing of the new table after Reject All", async () => {
  const file = wordFile("Hours.docx", par(run("Hours")) + HOURS + par(run("Closed on Sunday.")));
  await runAo(["open", file], {});
  editBody(file, inserted("Hours", "Winter hours come first."));
  expect((await runAo(["save", file, "--track"], {})).exit).toBe(0);
  editBody(file, inserted("Winter hours", "| Day | Hours |", "| Monday | 2 |"));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(flowOf(decided(file, "accept"))).toEqual([
    "Hours",
    "Winter hours come first.",
    "[Day | Hours / Monday | 2]",
    "",
    "[Day | Hours / Monday | 4]",
    "Closed on Sunday.",
  ]);
  expect(flowOf(decided(file, "reject"))).toEqual([
    "Hours",
    "[Day | Hours / Monday | 4]",
    "Closed on Sunday.",
  ]);
});
