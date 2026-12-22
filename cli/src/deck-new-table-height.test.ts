// A new table's rows: the height of the deck's own table's rows where the table fits its placeholder at it, else the
// height their text needs. A table whose foot still runs past its placeholder is flagged with what keeps it inside,
// a text size or its last rows on another slide, and is a fault the receipt names until one of them is written.
// A new table given a box lower than its rows' text needs is said in the receipt at the height it took, and why.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A slide file of a "Title and Content" slide whose content is a table of `rows` rows under its header. */
const tableSlide = (title: string, rows: number): string =>
  [
    '# slide · layout "Title and Content"',
    `title: ${title}`,
    "content:",
    "  | Hive | Supers | Swarmed |",
    ...Array.from(
      { length: rows },
      (_, i) => `  | Hive ${i + 1} | ${i + 2} | Smoked and checked before the frost |`,
    ),
    "",
  ].join("\n");

/** A new deck with one slide of these lines after its cover, saved, and the save's answer. */
async function deckOf(text: string): Promise<{ readonly file: string; readonly saved: string }> {
  const file = written("Apiary.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), text);
  return { file, saved: (await ao("save", file)).text };
}

/** Each row's height in slide n's table, in EMU, as the file holds it. */
function rowHeights(file: string, n: number): number[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : undefined;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1]));
}

const TABLE = /^\{[a-z0-9]+\} content · table \d+ × 3 · x [\d.]+ y ([\d.]+) w [\d.]+ h ([\d.]+) · /u;

/** The foot of slide n's table, in inches, from its line. */
function footOf(file: string, n: number): number {
  const line = readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .map((l) => TABLE.exec(l))
    .find((m) => m !== null);
  return Number(line?.[1] ?? NaN) + Number(line?.[2] ?? NaN);
}

const flagsOf = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => l.includes("⚑ the table's foot runs"));

describe("a new table in a deck whose own table's rows are 0.79 in high", () => {
  it("takes those rows where it fits its placeholder at them, else rows as tall as their text", async () => {
    const { file } = await deckOf(tableSlide("Supers by hive", 2));
    await ao("close", file);
    const tall = partsRewritten(
      new Uint8Array(readFileSync(file)),
      (d) => d.slides.filter((s) => s.pieces.some((p) => p.table !== null)).map((s) => s.part),
      (xml) => xml.replace(/<a:tr h="\d+"/gu, '<a:tr h="722376"'),
    );
    writeFileSync(file, tall);
    await ao("open", file);
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), tableSlide("Brood by hive", 6));
    writeFileSync(join(`${file}.ao`, "slides/02b.md"), tableSlide("Wax by hive", 2));
    const saved = await ao("save", file);
    expect({
      head: saved.text.split("\n")[0],
      // Seven rows at 0.79 in pass the placeholder's foot, at y 6.55 in; at their text's height they do not.
      seven: rowHeights(file, 3).map((h) => h < 722_376),
      inside: footOf(file, 3) <= 6.55,
      flagged: flagsOf(file, 3),
      three: rowHeights(file, 4),
    }).toEqual({
      head: "Saved Apiary.pptx: 2 changes written.",
      seven: [true, true, true, true, true, true, true],
      inside: true,
      flagged: [],
      three: [722_376, 722_376, 722_376],
    });
  });
});

describe("a new table taller than its placeholder at its text's height", () => {
  it("is flagged with a size and the rows that keep it inside, and the size written clears the fault", async () => {
    const { file } = await deckOf(tableSlide("Supers by hive", 13));
    const flags = flagsOf(file, 2);
    const size = /add `· text (\d+) pt`/u.exec(flags[0] ?? "")?.[1] ?? "";
    edit(file, 2, TABLE, (l) => l.replace(/ · widths /u, ` · text ${size} pt · widths `));
    const sized = await ao("save", file);
    expect({
      flags: flags.map((l) =>
        l.replace(/\{[a-z0-9]+\}/gu, "{A}").replace(/\d+\.\d\d/gu, "N").replace(/\d+/gu, "K"),
      ),
      under: Number(size) < 18 && Number(size) >= 12,
      foot: footOf(file, 2) < 6.555,
      after: flagsOf(file, 2),
      last: sized.text.split("\n").at(-1),
    }).toEqual({
      flags: [
        "  ⚑ the table's foot runs N in past the foot of its place, at y N in: add `· text K pt` to the end of the `{A} content · table K × K ·` line, or move its last K rows to another slide, to keep it inside",
      ],
      under: true,
      foot: true,
      after: [],
      last: "No fault new since ao open is left in the file.",
    });
  });

  it("is named among the faults new since ao open", async () => {
    const lines = (await deckOf(tableSlide("Supers by hive", 16))).saved.split("\n");
    const at = lines.findIndex((l) => l.startsWith("Faults new since ao open"));
    const named = lines
      .slice(at + 1)
      .some((l) => / content · table 17 × 3: ⚑ the table's foot runs \d+\.\d\d in past the foot of its place/u.test(l));
    // With no such heading the slice is the whole receipt, and the check passes wherever the receipt names the table.
    expect({ heading: at >= 0, named }).toEqual({ heading: true, named: true });
  });
});

describe("a new table written with a box its rows' text does not fit", () => {
  const boxed = (rows: number, h: string): string =>
    [
      '# slide · layout "Title Only"',
      "title: Supers by hive",
      `table · x 0.60 y 1.80 w 8.00 h ${h}`,
      "  | Hive | Supers |",
      ...Array.from({ length: rows }, (_, i) => `  | Hive ${i + 1} | ${i + 2} |`),
      "text box · x 0.60 y 5.60 w 8.00 h 0.50: Smoked and checked before the frost.",
      "",
    ].join("\n");

  it.each([
    ["nine rows", 9, "3.70"],
    ["one row", 1, "0.40"],
  ])("with %s under its header is said in the receipt at the height it took, and why", async (_, rows, h) => {
    const { file, saved } = await deckOf(boxed(rows, h));
    const said = `: a table of ${rows + 1} rows added, h (\\d+\\.\\d\\d), not the h ${h.replace(".", "\\.")} asked: (.*)$`;
    const line = new RegExp(said, "mu").exec(saved);
    const folder = /^\{[a-z0-9]+\} table \d+ × 2 · x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+) · /mu.exec(
      readFileSync(slidePath(file, 2), "utf8"),
    );
    expect({ h: line?.[1], why: line?.[2] }).toEqual({
      h: folder?.[1] ?? "no table line",
      why: "its rows need that for their text",
    });
  });
});
