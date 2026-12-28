// A text a save wrote that the next cell cuts off is named with the width that shows it whole, wider than the widest
// column a save's own widening makes: format.md's widths line sets any width up to Excel's widest column, and only a
// text wider than that is told to wrap alone.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BODY = "Guild of Kettle Menders, Rope Walks, Upland Ferry Crossings and Coastal Lamp Rooms";

/** Sheet "Guilds": a guild and its hall a row, column A 66 wide and B 20. */
function guilds(): XSheet {
  const s = new XSheet("Guilds");
  s.cols.push({ min: 1, max: 1, width: 66 }, { min: 2, max: 2, width: 20 });
  s.line(1, 1, [{ v: "Guild" }, { v: "Hall" }]);
  s.line(2, 1, [{ v: "Kettle Menders" }, { v: "Brine Hall" }]);
  return s;
}

/** The width of column A of the saved file's sheet. */
function widthOfA(file: string): number | null | undefined {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets[0]?.cols.get(1)?.size;
}

/** The workbook opened, A3 written with `text` and B3 beside it, saved: the receipt. */
async function written(file: string, text: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Guilds.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}A3: ${text}\nB3: Salt Hall\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a text cut off that a width past the save's own widest shows whole", () => {
  it("is named with that width, which the widths line then sets, and nothing is cut off", async () => {
    const file = bookFile("Guilds.xlsx", [guilds()]);
    const receipt = await written(file, BODY);
    expect(receipt).toContain("A3, which this save wrote, shows its text cut off by the next cell");
    const width = Number(/width (\d+) shows it whole \(it is 66\)/u.exec(receipt)?.[1]);
    expect({ width: width > 66 && width <= 255, wrap: receipt.includes("no column width") }).toEqual({
      width: true,
      wrap: false,
    });
    const looks = join(`${file}.ao`, "format.md");
    const shown = readFileSync(looks, "utf8");
    expect(shown).toContain("\nwidths: A 66 · B 20\n");
    writeFileSync(looks, shown.replace("widths: A 66 · B 20", `widths: A ${width} · B 20`));
    // The same text written again beside a filled cell, so this save looks for text cut off at the width it sets.
    const sheet = join(`${file}.ao`, "sheets/Guilds.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8")}A4: ${BODY}\nB4: Shoal Hall\n`);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit).toBe(0);
    expect(again.text).toContain("format.md line");
    expect(again.text).toContain("A4 (empty) → Guild of Kettle Menders");
    expect(again.text).not.toContain("cut off");
    expect(widthOfA(file)).toBe(width);
  });

  it("is told to wrap when it is wider than Excel's widest column", async () => {
    const file = bookFile("Guilds.xlsx", [guilds()]);
    const receipt = await written(file, [BODY, BODY, BODY, BODY].join("; "));
    expect(receipt).toContain("no column width a save sets shows it whole: wrap it");
  });
});
