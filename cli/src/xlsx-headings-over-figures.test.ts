// A heading is text, which stands at the left of its column, and the figures under it stand at the right, so on paper
// a heading looks to belong to the column before. On a sheet a save makes the headings over figures are set right as
// the figures are; a sheet that held cells keeps its headings, and the receipt says the line for a new one that stands
// at the left where the sheet's others stand right.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { parseA1 } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const inFolder = (file: string, path: string): string => join(`${file}.ao`, path);

/** A new workbook with those lines on Sheet1 and in format.md, saved; the receipt. */
async function made(rows: readonly string[], format = ""): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Groynes.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(inFolder(file, "sheets/Sheet1.md"), `${rows.join("\n")}\n`);
  if (format !== "") appendFileSync(inFolder(file, "format.md"), `\n## Sheet1\n${format}\n`);
  return { file, text: await save(file) };
}

async function save(file: string): Promise<string> {
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** How the saved file aligns each of those cells; "" where nothing does. */
function aligned(file: string, ...cells: string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  return cells.map((a1) => {
    const at = parseA1(a1);
    const c = at.ok ? s?.cells.get(at.range.top, at.range.left) : undefined;
    const align = c === undefined ? null : m.model.styles.classOf(c.xf)?.align;
    const h = align?.horizontal ?? "general";
    return `${h === "general" ? "" : h}${(align?.indent ?? 0) > 0 ? " in" : ""}`;
  });
}

const GROYNES = [
  "A1: Groynes of the bay",
  "3 | Groyne | Decked | Rivets | Bents | Warped | Firm | Warden",
  "4 | Capstan | 2019-04-02 | 40 | 12 | 75% | =D4*(1-E4) | Osier",
  "5 | Winch | 2021-06-15 | 55.5 | 16 | 50% | =D5*(1-E5) | Tallow",
  "6 | Hawser | 2022-03-09 | 38 | 10 | 40% | =D6*(1-E6) | Osier",
  "7 | All |  | =SUM(C4:C6) | =SUM(D4:D6) |  | =SUM(F4:F6) |",
];

it("sets the headings over the figures of a new sheet right, and says so once", async () => {
  const { file, text } = await made(GROYNES, "A3:G3: bold · fill D9E1F2");
  expect(aligned(file, "A3", "B3", "C3", "D3", "E3", "F3", "G3")).toEqual(["", "right", "right", "right", "right", "right", "left in"]);
  expect(aligned(file, "A1", "A4", "C4", "C7")).toEqual(["", "", "", ""]);
  const said = text.split("\n").filter((l) => l.includes("align right"));
  expect(said).toEqual(["- Sheet1!B3:F3, headings over figures, set right as the figures are, `align right` in format.md"]);
  expect(readFileSync(inFolder(file, "format.md"), "utf8")).toMatch(/^B3:F3: bold · fill D9E1F2 · align right$/mu);
});

it("leaves a heading a line aligns, the one that would end where it begins, and one over figures in the middle", async () => {
  const { file, text } = await made(GROYNES, "C3: align left\nD3: align center\nE4:E6: align center");
  expect(aligned(file, "B3", "C3", "D3", "E3", "F3")).toEqual(["", "left", "center", "", "right"]);
  expect(text).toContain("- Sheet1!F3, headings over figures, set right");
});

it("leaves the headings of a table, whose filter buttons would cover the end of a word at the right", async () => {
  const { file, text } = await made(GROYNES, "A3:G7: table Groynes");
  expect(aligned(file, "B3", "C3", "D3")).toEqual(["", "", ""]);
  expect(text).not.toContain("headings over figures");
});

it("widens the last column, whose heading ran on over the empty cells beside it", async () => {
  const { file, text } = await made(["1 | Groyne | Rivets in the decking", "2 | Capstan | 40", "3 | Winch | 55", "4 | Hawser | 38"]);
  expect(aligned(file, "B1")).toEqual(["right"]);
  expect(text).not.toContain("Cut off");
  const width = /^widths: .*\bB (\d+)/mu.exec(readFileSync(inFolder(file, "format.md"), "utf8"))?.[1];
  expect(Number(width)).toBeGreaterThan(15);
});

it("sets both rows of a heading right, and leaves one that stands over two columns, the cell beside it empty", async () => {
  const rows = ["1 | Groyne | Decking |  | Rivets", "2 |  | Bents | Rafters | set", "3 | Capstan | 12 | 4 | 40", "4 | Winch | 16 | 5 | 55", "5 | Hawser | 10 | 6 | 38"];
  const { file } = await made(rows);
  expect(aligned(file, "B1", "B2", "C2", "D1", "D2")).toEqual(["", "right", "right", "right", "right"]);
});

/** A workbook another program made: rivets and bents by groyne, their headings aligned so. */
function sent(align?: "right"): string {
  const s = new XSheet("Bay");
  const look = align === undefined ? {} : { s: { align } };
  s.line(1, 1, [{ v: "Groyne" }, { v: "Rivets", ...look }, { v: "Bents", ...look }]);
  s.line(2, 1, [{ v: "Capstan" }, { v: 40 }, { v: 12 }]);
  s.line(3, 1, [{ v: "Hawser" }, { v: 38 }, { v: 10 }]);
  return bookFile("Bay.xlsx", [s]);
}

const TYPED = "F1: Groyne\nG1: Rafters\nF2: Capstan\nG2: 7\nF3: Winch\nG3: 9\n";

it("says the line for a new heading at the left on a sheet whose others stand right, and changes nothing itself", async () => {
  const file = sent("right");
  await runAo(["open", file], NO_RENDERER);
  appendFileSync(inFolder(file, "sheets/Bay.md"), TYPED);
  const text = await save(file);
  expect(aligned(file, "B1", "G1")).toEqual(["right", ""]);
  expect(text).toContain(
    "Bay G1 stands at the left over figures, where the sheet's other headings over figures stand at the right: write `G1: align right` under ## Bay in format.md",
  );
  appendFileSync(inFolder(file, "format.md"), "\n## Bay\nG1: align right\n");
  expect(await save(file)).not.toContain("over figures");
  expect(aligned(file, "G1")).toEqual(["right"]);
});

it("says the line again where format.md, written whole as it was first typed, takes the headings back to the left", async () => {
  const look = "A3:G3: bold · fill D9E1F2";
  const { file } = await made(GROYNES, look);
  writeFileSync(inFolder(file, "format.md"), `## Sheet1\n${look}\n`);
  expect(await save(file)).toContain(
    "Sheet1 B3:F3 stand at the left over figures, and stood at the right before this save: write `B3:F3: align right` under ## Sheet1 in format.md",
  );
});

it("says nothing on a sheet whose headings over figures stand at the left", async () => {
  const file = sent();
  await runAo(["open", file], NO_RENDERER);
  appendFileSync(inFolder(file, "sheets/Bay.md"), TYPED);
  const text = await save(file);
  expect(aligned(file, "B1", "G1")).toEqual(["", ""]);
  expect(text).not.toContain("over figures");
});
