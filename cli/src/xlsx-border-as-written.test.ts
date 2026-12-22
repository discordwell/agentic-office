// A `border` no cell of the workbook has for a save to copy is drawn as a thin line in the automatic colour on each
// edge of each cell its line names (ECMA-376 Part 1, 18.8.4 border: left, right, top and bottom of style "thin", each
// coloured by index 64, the system foreground of 18.8.27), and the receipt says what it drew. Each result is read from
// the saved file.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const EDGE = (side: string): string => `<${side} style="thin"><color indexed="64"/></${side}>`;
const THIN = `<border>${["left", "right", "top", "bottom"].map(EDGE).join("")}<diagonal/></border>`;
const PLAIN = "<border><left/><right/><top/><bottom/><diagonal/></border>";

/** The markup of a part of the workbook on disk. */
function partText(file: string, part: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, part);
  return read?.ok === true ? read.xml.text : "";
}

/** The <border> of the first sheet's cell `at`, by its xf's borderId, and whether its xf applies it. */
function borderOf(file: string, at: string): { border: string; applied: boolean } {
  const sheet = partText(file, "/xl/worksheets/sheet1.xml");
  const styles = partText(file, "/xl/styles.xml");
  const s = Number(new RegExp(`<c r="${at}"(?: [^>]*)? s="(\\d+)"`, "u").exec(sheet)?.[1] ?? "0");
  const xfs = /<cellXfs[^>]*>(.*?)<\/cellXfs>/su.exec(styles)?.[1] ?? "";
  const xf = xfs.match(/<xf [^>]*?(?:\/>|>.*?<\/xf>)/gsu)?.[s] ?? "";
  const id = Number(/borderId="(\d+)"/u.exec(xf)?.[1] ?? "0");
  const borders = /<borders[^>]*>(.*?)<\/borders>/su.exec(styles)?.[1] ?? "";
  const border = borders.match(/<border(?: [^>]*)?>.*?<\/border>/gsu)?.[id] ?? "";
  return { border, applied: /applyBorder="1"/u.test(xf) };
}

it("draws a thin automatic line on each edge of a new workbook's cells, and says so", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Bins.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  writeFileSync(join(folder, "sheets/Sheet1.md"), "A1: Part\nB1: Count\nA3: Hinges\nB3: 12\n");
  const format = join(folder, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nA3:B3: bold · border\n`);

  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).not.toMatch(/Not written/u);
  expect(saved.text).toMatch(/A3:B3.*a thin line in the automatic colour on each edge/u);
  expect([borderOf(file, "A3"), borderOf(file, "B3")]).toEqual([
    { border: THIN, applied: true },
    { border: THIN, applied: true },
  ]);
  expect(borderOf(file, "A1").border).toBe(PLAIN);
  expect(readFileSync(format, "utf8")).toMatch(/^A3:B3: bold · border$/mu);
});

it("takes a border off cells whose line states it no more, and leaves the rest of their look", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Scree bins.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  writeFileSync(join(folder, "sheets/Sheet1.md"), "A1: Part\nB1: Count\nC1: Cost\nA2: Hinges\nB2: 12 dry\nC2: 4.5 dry\n");
  const format = join(folder, "format.md");
  const lines = "A1:C1: bold · border\nC2: number 0.00 · border\n";
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${lines}`);
  expect((await runAo(["save", file], NO_RENDERER)).text).not.toMatch(/Not written/u);
  expect([borderOf(file, "C1"), borderOf(file, "C2")].map((b) => b.border)).toEqual([THIN, THIN]);

  // The header's line comes to name two cells, the third is called plain, and the cost's line drops the word.
  const now = readFileSync(format, "utf8")
    .replace(/^A1:C1: bold · border$/mu, "A1:B1: bold · border\nC1: plain")
    .replace(/^C2: number 0\.00 · border$/mu, "C2: number 0.00");
  writeFileSync(format, now);
  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).not.toMatch(/Not written/u);
  expect([borderOf(file, "A1"), borderOf(file, "B1")].map((b) => b.border)).toEqual([THIN, THIN]);
  expect([borderOf(file, "C1"), borderOf(file, "C2")].map((b) => b.border)).toEqual([PLAIN, PLAIN]);
  const laid = readFileSync(format, "utf8");
  expect(laid).toMatch(/^A1:B1: bold · border$/mu);
  expect(laid).toMatch(/^C2: number 0\.00$/mu);
  expect(laid).not.toMatch(/^C1: /mu);
});

