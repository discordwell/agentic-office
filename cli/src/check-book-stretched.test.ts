// ao check on a picture of a workbook that is drawn out of its own shape since a script made the columns under it wider,
// or put another image in its place.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { bandPng, framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const SQUARE = framedSquarePng(60, 0, 20);

/** Sheet "Dues" with a mark over A1 to C5; `first`: how wide column A is, in Excel's unit. */
function dues(first: number, png = SQUARE): string {
  const s = new XSheet("Dues");
  s.cols.push({ min: 1, max: 1, width: first }, { min: 2, max: 3, width: 7 });
  s.line(7, 1, [{ v: "Boat" }, { v: "Berths" }, { v: "Due" }]);
  s.line(8, 1, [{ v: "Skiff" }, { v: 12 }, { v: 150 }]);
  s.pictures.push({ name: "Mark", descr: "Mark of the quay", png, from: [0, 0], to: [2, 5] });
  return bookFile("Dues.xlsx", [s]);
}
async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a picture that columns pulled wide", async () => {
  expect(await said(dues(40), dues(7))).toEqual([
    expect.stringMatching(/^- sheet "Dues", the picture "Mark of the quay" on A1: it is drawn \d\.\d times as wide as its own shape: it hangs between two cells, and columns between them have another width now\. Give it the size it had, and hang it on its first cell alone \(openpyxl: image\.anchor = OneCellAnchor\(_from=image\.anchor\._from, ext=XDRPositiveSize2D\(\d+, 952500\)\)\)\.$/u),
  ]);
});

it("names another image in a frame of the first one's shape", async () => {
  expect(await said(dues(7, bandPng(200, 50, 20, 180)), dues(7))).toEqual([
    expect.stringMatching(/^- sheet "Dues", the picture "Mark of the quay" on A1: it is drawn \d\.\d times as high as its own shape: another image was put in the frame of one that had another shape\. Give it its own shape, and hang it on its first cell alone \(openpyxl: /u),
  ]);
});

it("says nothing of one that keeps its shape, or that was as wide before", async () => {
  expect(await said(dues(8), dues(7))).toEqual([]);
  expect(await said(dues(40), dues(40))).toEqual([]);
  expect(await said(dues(38), dues(40))).toEqual([]);
});
