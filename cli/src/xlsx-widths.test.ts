// A workbook save's own widening: said as done to keep the sheet readable, under a heading of its own and never under
// the cut-off heading or beside "as it was"; and a text that shows whole in its column's font is neither called cut
// off nor widened. The save widens a column only so a number shows, not ###; text it wrote that the next cell cuts off
// is named with the width that shows it, for the agent to decide.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, narrowText } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const notes = (file: string): string => join(`${file}.ao`, "sheets/Notes.md");

/** The width of a column of the saved file's first sheet. */
function widthOf(file: string, col: number): number | undefined {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return s?.cols.get(col)?.size ?? s?.defaultWidth;
}

/** The heading a receipt line sits under: the last line above it that is not a list item. */
function headingOf(receipt: string, line: RegExp): string | null {
  const lines = receipt.split("\n");
  const at = lines.findIndex((l) => line.test(l));
  if (at < 0) return null;
  return lines.slice(0, at).findLast((l) => !l.startsWith("- ")) ?? null;
}

/** Sheet "Sums": B2 holds 1,234.50 in a column 9 wide, between two texts; a sum of nine digits shows ### there. */
function narrowSum(): XSheet {
  const s = new XSheet("Sums");
  s.cols.push({ min: 2, max: 2, width: 9 });
  s.line(1, 1, [{ v: "Item" }, { v: "Sum" }, { v: "Note" }]);
  s.line(2, 1, [{ v: "rent" }, { v: 1234.5, s: { numFmt: "#,##0.00" } }, { v: "paid" }]);
  return s;
}

describe("a workbook save's own widening", () => {
  it("is said as done, under its own heading, with no word of undoing it", async () => {
    const file = bookFile("Sums.xlsx", [narrowSum()]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "sheets/Sums.md");
    const text = readFileSync(path, "utf8");
    expect(text).toContain("1,234.50");
    writeFileSync(path, text.replace("1,234.50", "123,456,789.50"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const widened = /column B widened from 9 to /u;
    expect(saved.text).toMatch(widened);
    const heading = headingOf(saved.text, widened);
    expect(heading).not.toBe("Cut off in print now:");
    expect(heading).not.toMatch(/^Saved /u);
    expect(saved.text).not.toContain("as it was");
    expect(saved.text).not.toContain("leave the width");
  });

  it("leaves a text column as it is, and names the text it wrote cut off with the width that shows it", async () => {
    const file = bookFile("Notes.xlsx", [narrowText()]);
    await runAo(["open", file], NO_RENDERER);
    const long = "reassessed accounts in arrears, overdue since the spring";
    writeFileSync(notes(file), readFileSync(notes(file), "utf8").replace(/\bshort\b/u, long));
    const saved = await runAo(["save", file], NO_RENDERER);
    const named =
      /^- Notes column A: A3, which this save wrote, shows its text cut off by the next cell; width (\d+) shows it whole/mu;
    const width = Number(named.exec(saved.text)?.[1]);
    expect({ exit: saved.exit, widthA: widthOf(file, 1), named: width > 24 }).toEqual({
      exit: 0,
      widthA: 24,
      named: true,
    });
    expect(headingOf(saved.text, named)).toBe("Cut off in print now:");
    // The width the receipt names shows the text whole: written as told, the next save calls nothing cut off.
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(
      format,
      readFileSync(format, "utf8").replace(/^widths: A 24\b/mu, `widths: A ${width}`),
    );
    const again = await runAo(["save", file], NO_RENDERER);
    expect({
      exit: again.exit,
      widthA: widthOf(file, 1),
      cut: again.text.includes("Cut off"),
    }).toEqual({
      exit: 0,
      widthA: width,
      cut: false,
    });
  });

  it("does not call a text cut off that shows whole in its column's font", async () => {
    const file = bookFile("Notes.xlsx", [narrowText()]);
    await runAo(["open", file], NO_RENDERER);
    expect(readFileSync(notes(file), "utf8")).not.toContain("# too narrow in print");
  });
});
