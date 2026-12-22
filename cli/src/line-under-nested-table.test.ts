// A line typed, or moved, right under a table whose last row holds a table in a cell stands after the outer table.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { SAVES } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const table = (...rows: string[][]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' +
  `${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
const words = (...texts: string[]): string[] => texts.map((t) => par(run(t)));
const TIMES = table(words("In", "Out"), words("1", "2"));
const OUTER = table(words("Bed", "Water"), [par(run("Roses")), TIMES + par(run("Early."))]);
const SHOWN = "[Bed | Water / Roses | [In | Out / 1 | 2]¶Early.]";

describe.each(SAVES)("under a table that ends with a table in a cell, saved $how", ({ flags }) => {
  it.each<[string, (lines: string[]) => string[], string[]]>([
    [
      "a new line",
      inserted("| 1 | 2 |", "Shut the gate."),
      ["Beds", SHOWN, "Shut the gate.", "Paths", "Rakes", "Hoses", "Cans"],
    ],
    [
      "a line moved from below",
      (lines) =>
        inserted(
          "| 1 | 2 |",
          lines.find((l) => l.endsWith("Hoses")) ?? "",
        )(lines.filter((l) => !l.endsWith("Hoses"))),
      ["Beds", SHOWN, "Hoses", "Paths", "Rakes", "Cans"],
    ],
  ])("%s stands after the outer table", async (_, edit, flow) => {
    const below = words("Paths", "Rakes", "Hoses", "Cans").join("");
    const file = wordFile("Beds.docx", par(run("Beds")) + OUTER + below);
    await runAo(["open", file], {});
    editBody(file, edit);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(flowOf(decided(file, "accept"))).toEqual(flow);
    if (flags.length > 0)
      expect(flowOf(decided(file, "reject"))).toEqual(["Beds", SHOWN, "Paths", "Rakes", "Hoses", "Cans"]);
  });
});
