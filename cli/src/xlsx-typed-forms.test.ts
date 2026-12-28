// Text typed in the forms Excel reads as a time or a fraction is stored as that number, in the number format Excel
// gives the form: 7:30 PM, 7 PM, hours past a day, 25:30, and 1 1/2. What Excel keeps as text stays text, and the
// receipt says of a time written without the space Excel needs how to write it. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetPath = (file: string, name = "Sheet1"): string => join(`${file}.ao`, "sheets", `${name}.md`);

async function newBook(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Raku.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** What a cell of the first sheet holds, a number to nine places, and its number format. */
function cell(file: string, row: number, col: number): readonly [string | number | null, string] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const v = c?.cached ?? c?.input;
  const held = v?.kind === "number" ? Number(v.n.toFixed(9)) : v?.kind === "text" ? v.s : null;
  return [held, c === undefined ? "" : (m.model.styles.xf(c.xf)?.code ?? "")];
}

/** A new workbook with these texts typed down column B, saved. */
async function typedDown(texts: readonly string[]) {
  const file = await newBook();
  writeFileSync(sheetPath(file), `B1: raku\n${texts.map((t, k) => `B${k + 2}: ${t}`).join("\n")}\n`);
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect(exit, text).toBe(0);
  const laid = readFileSync(sheetPath(file), "utf8");
  return { file, text, laid, cells: texts.map((_, k) => cell(file, k + 2, 2)) };
}

const at = (h: number, m: number, s = 0): number => Number(((h * 3600 + m * 60 + s) / 86_400).toFixed(9));

/** Text typed, what the cell holds, its number format, and the text the folder shows it as. */
const READ: readonly (readonly [string, number, string, string])[] = [
  ["7:30 PM", at(19, 30), "h:mm AM/PM", "19:30"],
  ["7:30 am", at(7, 30), "h:mm AM/PM", "07:30"],
  ["12:00 AM", 0, "h:mm AM/PM", "00:00"],
  ["12:15 pm", at(12, 15), "h:mm AM/PM", "12:15"],
  ["7:30 p", at(19, 30), "h:mm AM/PM", "19:30"],
  ["7:30:15 PM", at(19, 30, 15), "h:mm:ss AM/PM", "19:30:15"],
  ["7 PM", at(19, 0), "h:mm AM/PM", "19:00"],
  ["25:30", at(25, 30), "[h]:mm:ss", "25:30"],
  ["24:00", 1, "[h]:mm:ss", "24:00"],
  ["100:05:10", at(100, 5, 10), "[h]:mm:ss", "100:05:10"],
  ["1 1/2", 1.5, "# ?/?", "1 1/2"],
  ["0 3/4", 0.75, "# ?/?", "0 3/4"],
  ["-1 1/4", -1.25, "# ?/?", "-1 1/4"],
  ["2 5/16", 2.3125, "# ??/??", "2 5/16"],
];

describe("a time or a fraction typed as in Excel", () => {
  it("is stored as its number in the format Excel gives its form, and reads back as that number", async () => {
    const { file, text, laid, cells } = await typedDown(READ.map(([t]) => t));
    expect(READ.map(([t], k) => [t, ...(cells[k] ?? [])])).toEqual(READ.map(([t, n, code]) => [t, n, code]));
    expect(laid.match(/^B\d+: .*$/gmu)?.slice(1)).toEqual(READ.map(([, , , shown], k) => `B${k + 2}: ${shown}`));
    expect(text).toContain("take the number format [h]:mm:ss, as typed");
    // The folder's own texts typed anew give the same numbers.
    const again = await typedDown(READ.map(([, , , shown]) => shown));
    expect(again.cells.map(([n]) => n)).toEqual(READ.map(([, n]) => n));
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("goes with a day as the time of that day", async () => {
    const { cells } = await typedDown(["2031-05-12 7:30 PM", "2031-05-12 19:30", "2031-05-12 7 am"]);
    const day = 47_980;
    expect(cells.map(([n]) => n)).toEqual([day + 0.8125, day + 0.8125, Number((day + 7 / 24).toFixed(9))]);
  });

  it("stays text where Excel reads none, or where a leading ' says so", async () => {
    const kept = ["7:30PM", "7pm", "13:30 PM", "7:75", "5 A", "3/4", "16:9", "1 1/0", "7:30 till 9"];
    const { text, cells } = await typedDown([...kept, "'7:30 PM"]);
    expect(cells.map(([v]) => v)).toEqual([...kept, "7:30 PM"]);
    expect(text).toContain(
      "stored as text, so a sum leaves it out: Sheet1!B2 7:30PM (as a time: 7:30 PM), Sheet1!B3 7pm (as a time: 7:00 PM)\n",
    );
  });
});

it("sums fractions to a fraction that shows the whole sum, or else to a number", async () => {
  const { cells } = await typedDown([
    "1 1/2", "2 5/16", "=B2+B3", // 3 13/16
    "0 1/7", "=B2+B5", // 1 9/14, which # ?/? shows as 1 2/3
    "=B2*3",
  ]);
  expect(cells.filter((_, k) => [2, 4, 5].includes(k))).toEqual([
    [3.8125, "# ??/??"],
    [1.642857143, "General"],
    [4.5, "General"],
  ]);
});

it("says what a cell shows that counts hours by the day, and how to show the hours typed", async () => {
  const s = new XSheet("Stints");
  s.line(1, 1, [{ v: "raku" }, { v: "bisque" }]);
  s.line(2, 1, [{ v: "one" }, { v: 0.25, s: { numFmt: "h:mm" } }]);
  s.line(3, 1, [{ v: "two" }, { v: 0.5, s: { numFmt: "h:mm" } }]);
  const file = bookFile("Stints.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = sheetPath(file, "Stints");
  writeFileSync(path, readFileSync(path, "utf8").replace("06:00", "25:30").replace("12:00", "7:30 PM"));
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect([exit, cell(file, 2, 2), cell(file, 3, 2)]).toEqual([0, [at(25, 30), "h:mm"], [at(19, 30), "h:mm"]]);
  expect(text).toContain(
    "Stints!B2: typed 25:30, shows 1:30, as its own number format h:mm stands; to show it as typed, write in format.md `B2: number [h]:mm:ss`",
  );
  expect(text).not.toContain("Stints!B3: typed");
});

it("shows a workbook's own hours past a day as those hours, and reads them back", async () => {
  const s = new XSheet("Stints");
  s.line(1, 1, [{ v: "raku" }, { v: "bisque" }]);
  s.line(2, 1, [{ v: "one" }, { v: 26.25 / 24, s: { numFmt: "[h]:mm" } }]);
  s.line(3, 1, [{ v: "two" }, { v: 7.5 / 24, s: { numFmt: "[h]:mm" } }]);
  const file = bookFile("Stints.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = sheetPath(file, "Stints");
  expect(readFileSync(path, "utf8")).toMatch(/^B2: 26:15\n.*\nB3: 07:30$/mu);
  writeFileSync(path, readFileSync(path, "utf8").replace("07:30", "26:15"));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect([cell(file, 2, 2), cell(file, 3, 2)]).toEqual([
    [26.25 / 24, "[h]:mm"],
    [26.25 / 24, "[h]:mm"],
  ]);
});

it("is read so in a list too, where its column holds times of day, and points of a match and sizes stay words", async () => {
  const list = written("raku.csv", new TextEncoder().encode("raku,bisque,size\n7:30 PM,25:17,1/2\n11 AM,21:25,1 1/2\n"));
  const file = join(dirname(list), "raku.xlsx");
  expect((await runAo(["new", file, "--from", list], NO_RENDERER)).exit).toBe(0);
  expect([cell(file, 2, 1), cell(file, 3, 1)]).toEqual([
    [at(19, 30), "h:mm AM/PM"],
    [at(11, 0), "h:mm AM/PM"],
  ]);
  const words = [2, 3].flatMap((row) => [2, 3].map((col) => cell(file, row, col)[0]));
  expect(words).toEqual(["25:17", "1/2", "21:25", "1 1/2"]);
});
