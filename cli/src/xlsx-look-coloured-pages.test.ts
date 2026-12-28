// The pages of a plan that hold its bars and no value, under the dates of the page above and beside the names of the
// page to the left: LibreOffice leaves out a page on which no cell holds anything, so it is handed a copy that holds
// something there, for a look at the workbook and at one range of it, and the note counts them as pages that show
// something. What a look does leave out of a range it says. Seen through a stand-in soffice;
// xlsx-look-coloured-pages.harness.ts runs the real one.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { plan } from "./testing/plan-book.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** The look's words, and the addresses LibreOffice is handed something in. */
async function looked(file: string, ...args: readonly string[]) {
  const office = cannedSoffice([textPdf([{ lines: ["Trellis"] }])]);
  const was = readFileSync(file);
  const said = await runAo(["look", file, ...args], office.env);
  expect(said.exit, said.text).toBe(0);
  expect(readFileSync(file).equals(was)).toBe(true);
  const read = modelOf(office.sent()[0] ?? new Uint8Array());
  if (typeof read === "string") throw new Error(read);
  const cells = read.model.sheets[0]?.cells;
  const held = (cells?.rowNumbers() ?? []).flatMap((r) => (cells?.row(r) ?? []).filter((c) => c.input.kind !== "empty"));
  /** How many cells of columns `left` to `right` and rows `top` to `bottom` hold something. */
  const within = (left: number, right: number, top: number, bottom: number): number =>
    held.filter(({ at }) => at.col >= left && at.col <= right && at.row >= top && at.row <= bottom).length;
  return { text: said.text, within };
}

/** A new workbook with these lines in its sheet's file and under its heading in format.md. */
async function book(lines: readonly string[], looks: readonly string[]): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Trellises.xlsx");
  expect((await runAo(["new", file], { PATH: "" })).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  const saved = await runAo(["save", file], { PATH: "" });
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

describe.each(["rule", "fills"] as const)("a plan's bars drawn by %s", (by) => {
  it("are printed on the pages that hold them alone, the workbook's and a range's", async () => {
    const file = await plan(by);

    const whole = await looked(file);
    const range = await looked(file, "--range", "D2:U60");

    // The pages across begin at columns H and O and the second down at row 47, or the range's at D, L and T and at 48:
    // a row or a column sooner or later in another program, so the cells beside each break are not counted.
    expect(whole.within(9, 13, 49, 60)).toBeGreaterThan(0);
    expect(whole.within(16, 21, 49, 60)).toBeGreaterThan(0);
    for (const [left, right] of [[4, 10], [13, 18]] as const) {
      expect(range.within(left, right, 2, 45)).toBeGreaterThan(0);
      expect(range.within(left, right, 50, 60)).toBeGreaterThan(0);
    }
    expect(whole.text).not.toContain("hold no value");
    expect(whole.text).not.toContain("holds no value");
    expect(range.text).not.toContain("not drawn here");
  });
});

it("says which pages of a range it leaves out", async () => {
  const file = await book(["A1: Trellis", "A60: Cloche", "A130: Trug"], []);
  const { text } = await looked(file, "--range", "A1:C140");
  expect(text).not.toContain("not drawn");

  const past = await looked(file, "--range", "A1:C59");
  expect(past.text).toMatch(
    /^Sheet1!A1:C59 takes 2 pages, and page 2 is not drawn here, as LibreOffice leaves out a page with no value or formula on it\.$/mu,
  );
});

it("counts a range's pages from its own first row, and says where it draws none of them", async () => {
  const file = await book(["A1: Trellis", "A130: Trug"], ["B70: fill FFC000"]);
  const { text } = await looked(file, "--range", "A60:C90");
  expect(text).toMatch(
    /^Sheet1!A60:C90 takes 1 page, not drawn here, as LibreOffice leaves out a page with no value or formula on it: the page drawn is an empty one\.$/mu,
  );
});

it("does not say a page with a border on it is left out", async () => {
  const file = await book(["A1: Trellis"], ["B70: border thin"]);
  const { text } = await looked(file);
  expect(text).toContain('sheet "Sheet1" prints 2 pages; page 2 holds no value');
  expect(text).not.toContain("not drawn here");
});
