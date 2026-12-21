// The h of a table's line is the height its rows share: a new table's rows alike, a table's that stands in the
// proportions they have, each row at least as tall as its text. Asked less than its text needs, a new table is made at
// that height and says so, and a table that stands keeps its rows and says the least h they take.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = /^\{[a-z0-9]+\} table \d+ × 2 · x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+)/u;
const LONG = "Checked twice a week from the first frost until the last nets are lifted and dried";

/** A new deck with a slide holding a table of three rows, its line asking `h`, saved; its file and the receipt. */
async function tableOf(h: string, last = "6"): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Net tally.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const lines = [
    '# slide · layout "Title Only"',
    "title: Nets by evening",
    `table · x 0.90 y 1.90 w 4.00 h ${h} · widths 2.00, 2.00 in`,
    "  | Evening | Nets |",
    "  | Monday | 4 |",
    `  | Thursday | ${last} |`,
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  return { file, ...(await ao("save", file)) };
}

/** The heights of the table's rows on slide 2, and of its frame, in inches, as the file holds them. */
function heights(file: string): { rows: number[]; frame: number } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  const cy = /<p:xfrm>[\s\S]*?<a:ext cx="\d+" cy="(\d+)"/u.exec(xml.slice(xml.indexOf("<p:graphicFrame")))?.[1];
  const inches = (emu: string | undefined): number => Math.round(Number(emu) / 9144) / 100;
  return { rows: [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => inches(m[1])), frame: inches(cy) };
}

const lineH = (file: string): string =>
  readFileSync(slidePath(file, 2), "utf8").split("\n").map((l) => TABLE.exec(l)?.[1]).find((h) => h !== undefined) ?? "";

/** The h of the table's line written again, saved. */
async function asked(file: string, h: string): Promise<{ exit: number; text: string }> {
  edit(file, 2, TABLE, (l) => l.replace(/ h [\d.]+/u, ` h ${h}`));
  return ao("save", file);
}

it("makes a new table at the height its line asks, its rows alike", async () => {
  const { file, exit, text } = await tableOf("2.40");
  expect(exit).toBe(0);
  expect(text).toMatch(/: a table of 3 rows added$/mu);
  expect(heights(file)).toEqual({ rows: [0.8, 0.8, 0.8], frame: 2.4 });
  expect(lineH(file)).toBe("2.40");
});

it("gives a row whose text needs more than its share that height, and the others the rest", async () => {
  const { file } = await tableOf("3.00", LONG);
  const { rows, frame } = heights(file);
  expect(frame).toBe(3);
  expect(rows[0]).toBe(rows[1]);
  expect(rows[2]).toBeGreaterThan(1);
  expect((rows[0] ?? 0) + (rows[1] ?? 0) + (rows[2] ?? 0)).toBeCloseTo(3, 1);
});

it("makes a new table as tall as its text where its line asks less, and says so", async () => {
  const { file, exit, text } = await tableOf("0.50");
  const { frame } = heights(file);
  expect(exit).toBe(0);
  expect(frame).toBeGreaterThan(0.9);
  expect(text).toContain(`h ${frame.toFixed(2)}, not the h 0.50 asked: its rows need that for their text`);
});

it("gives a table that stands a new h in the proportions its rows have", async () => {
  const { file } = await tableOf("2.40");
  await ao("close", file);
  const uneven = partsRewritten(
    new Uint8Array(readFileSync(file)),
    (d) => d.slides.filter((s) => s.pieces.some((p) => p.table !== null)).map((s) => s.part),
    (xml) => {
      const hs = [914_400, 457_200, 457_200];
      return xml.replace(/<a:tr h="\d+"/gu, () => `<a:tr h="${hs.shift() ?? 0}"`).replace(/cy="2194560"/u, 'cy="1828800"');
    },
  );
  writeFileSync(file, uneven);
  await ao("open", file);
  expect(lineH(file)).toBe("2.00");
  const saved = await asked(file, "3.60");
  expect(saved.exit).toBe(0);
  expect(saved.text.split("\n")[0]).toBe("Saved Net tally.pptx: 1 change written.");
  expect(heights(file)).toEqual({ rows: [1.8, 0.9, 0.9], frame: 3.6 });
  expect(lineH(file)).toBe("3.60");
});

it("keeps the rows of a table that stands where a new h is less than their text needs, and names the least", async () => {
  const { file } = await tableOf("2.40");
  const saved = await asked(file, "0.50");
  expect(saved.exit).toBe(1);
  const least = /its rows need h (\d+\.\d\d) for their text, more than h 0\.50/u.exec(saved.text)?.[1] ?? "";
  expect(heights(file).frame).toBe(2.4);
  expect(lineH(file)).toBe("2.40");
  const again = await asked(file, least);
  expect(again.exit).toBe(0);
  expect(lineH(file)).toBe(least);
});
