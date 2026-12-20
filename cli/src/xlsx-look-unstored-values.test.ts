// ao look on a workbook draws formula cells that hold no stored value with the values the renderer works out. The
// look says which cells those are, so a drawing of them is read as the renderer's working and not as what the file
// holds; a sheet whose formulas all hold their values gets no such line. A stand-in soffice draws the pages.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

/** Sheet `name`: four hulls and their fathoms, with a doubling formula beside each, stored or not. */
function sheet(name: string, stored: boolean): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Hull" }, { v: "Fathom" }, { v: "Rigged" }]);
  ["Gunwale", "Keelson", "Tiller", "Bowsprit"].forEach((h, k) =>
    s.line(k + 2, 1, [
      { v: h },
      { v: k + 3 },
      stored ? { f: `B${k + 2}*2`, v: (k + 3) * 2 } : { f: `B${k + 2}*2` },
    ]),
  );
  return s;
}

const look = async (sheets: XSheet[]): Promise<string> => {
  const file = written(
    "Hulls.xlsx",
    writeXlsx({ title: "Hulls", sheets, names: [], date1904: false }),
  );
  const said = await runAo(["look", file], drawing([["1"]]));
  expect(said.exit).toBe(0);
  return said.text;
};

describe("ao look on a workbook whose formula cells hold no stored value", () => {
  it("names the cells whose drawn values are the renderer's working", async () => {
    expect(await look([sheet("Gunwale", false)])).toContain(
      'sheet "Gunwale": 4 formula cells hold no stored value (C2, C3, C4, C5): the pages show what the renderer works out for them, and Excel works them out itself when it opens the file',
    );
  });

  it("says nothing of a sheet whose formulas hold their values", async () => {
    expect(await look([sheet("Keelson", true)])).not.toContain("no stored value");
  });
});
