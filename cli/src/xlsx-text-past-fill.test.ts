// A long text in a sheet's last column runs on over the empty columns after it and prints on the pages they make. A
// workbook's look counts those pages as held, a shaded column further right or not, and says of a text that sets the
// printed width what a save's receipt says: the wrap that keeps it in its column, and the pages that leaves.
import { appendFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

const TEXT = "This one had its old rope taken off in the spring and is to be looked at again before the first storms of the autumn come in. ".repeat(2).trim();
const SHADE = { fill: "DDEEFF" } as const;

/** Sheet "Punts": 90 rows of a name, a figure and, in rows 5 and 80, a long text; column `shaded` filled all the way. */
function punts(shaded: number | null, texts: readonly number[] = [3]): string {
  const s = new XSheet("Punts");
  for (let r = 1; r <= 90; r++) {
    s.line(r, 1, [{ v: r === 1 ? "Punt" : `Punt ${r}` }, { v: r === 1 ? "Length" : r / 10 }]);
    if (r === 5 || r === 80) s.line(r, texts[r === 5 ? 0 : texts.length - 1] ?? 3, [{ v: TEXT }]);
    if (shaded !== null) s.line(r, shaded, [{ s: SHADE }]);
  }
  return bookFile("Punts.xlsx", [s]);
}
/** What the look says of how the sheet prints, and of its pages that hold no value. */
async function looked(file: string): Promise<{ prints: string; note: string | undefined }> {
  const look = await runAo(["look", file], drawing([["1"], ["2"]]));
  expect(look.exit, look.text).toBe(0);
  const lines = look.text.split("\n");
  return {
    prints: lines.find((l) => l.startsWith('sheet "Punts" prints about')) ?? "",
    note: lines.find((l) => /^sheet "Punts" prints \d+ pages/u.test(l)),
  };
}
async function saved(file: string, name: string, line: string): Promise<void> {
  await runAo(["open", file], {});
  appendFileSync(join(`${file}.ao`, name), `${line}\n`);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
}

describe("a long text in the last column", () => {
  it("holds the pages it runs onto, so no page is said to hold nothing where a shaded column lies past it", async () => {
    // The shade in column Z lies past the end of the text, on the last page across that it runs onto.
    const { prints, note } = await looked(punts(26));
    expect(prints).toMatch(/^sheet "Punts" prints about [3-9] pages wide and 2 tall/u);
    expect(note).toBeUndefined();
  });

  it("has the columns past it deleted, not those it runs over, where they alone print the pages that hold nothing", async () => {
    const file = punts(60);
    const { note } = await looked(file);
    const cut = /`(delete columns ([A-Z]+) to BH)`/u.exec(note ?? "");
    expect(note).toMatch(/hold no value/u);
    // Column C holds the text and column D is the first it runs over.
    expect(cut?.[2]).not.toBe("D");
    await saved(file, "sheets/Punts.md", cut?.[1] ?? "");
    expect((await looked(file)).note).toBeUndefined();
  });

  it("is given its wrap, which leaves the pages said", async () => {
    const file = punts(null);
    const { prints } = await looked(file);
    expect(prints).toContain("C5's text runs to column");
    expect(prints).toContain(
      "`wrap` on a line for column C's cells in format.md keeps it in its column, so the sheet prints one page across at about 100%",
    );
    await saved(file, "format.md", "C1:C90: wrap");
    expect((await looked(file)).prints).toMatch(/^sheet "Punts" prints about 1 page wide [^;]*at about 100% on Letter/u);
  });

  it("is given one wrap with the texts of another column that run as far", async () => {
    const { prints } = await looked(punts(null, [3, 5]));
    expect(prints).toContain(
      "`wrap` on a line for the cells of columns C and E in format.md keeps the texts in their columns, so the sheet prints one page across",
    );
  });
});
