// A piece line a save holds back for one refused item, on a piece whose box the same save changed itself: the line
// the folder keeps reads the box as the file now holds it, with the refused item as it was written, so taking that
// item back leaves nothing to save and the folder closes.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, tallTableOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u;
const lineOf = (file: string, n: number, find: RegExp): string =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .find((l) => find.test(l)) ?? "";
const boxOf = (line: string): string[] => BOX.exec(line)?.slice(1, 5) ?? [];
/** Slide n's table as the file holds it: its frame's height and the sum of its rows' heights, in inches. */
function tableHigh(file: string, n: number): { frame: string; rows: string } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  const frames = (read?.ok === true ? read.xml.text : "").split("</p:graphicFrame>");
  const xml = frames.find((f) => f.includes("<a:tbl>")) ?? "";
  const inches = (emu: number): string => (emu / 914_400).toFixed(2);
  const cy = /<p:xfrm>[\s\S]*?<a:ext cx="\d+" cy="(\d+)"/u.exec(xml)?.[1];
  const rows = [...xml.matchAll(/<a:tr h="(\d+)"/gu)].map((m) => Number(m[1]));
  return { frame: cy === undefined ? "" : inches(Number(cy)), rows: inches(rows.reduce((a, b) => a + b, 0)) };
}
/** The layout whose places are left and right, by the name the folder's theme lists it under. */
const halves = (file: string): string =>
  /^- "([^"]+)": title, left, right/mu.exec(readFileSync(`${file}.ao/theme.md`, "utf8"))?.[1] ?? "";

it("keeps a table's line at the height the save refit its frame to, beside the item it refused", async () => {
  // The frame is 1.00 in taller than its rows, which the table's line names.
  const file = written("Plum crates.pptx", tallTableOn(generatedDeck("briefing.6"), 4));
  await ao("open", file);
  const table = / content · table \d+ × \d+ · /u;
  const rows = /· rows ([\d.]+) in high/u.exec(lineOf(file, 4, table))?.[1] ?? "";
  const widths = " · widths 3.00, 3.00, 2.75, 2.75 in · cell fills {zzzzzz} 595959";
  edit(file, 4, table, (l) => l.replace(/ · widths [\d., ]+ in/u, widths));
  const first = await ao("save", file);
  const kept = lineOf(file, 4, table);
  edit(file, 4, table, (l) => l.replace(" · cell fills {zzzzzz} 595959", ""));
  const second = await ao("save", file);
  const closed = await ao("close", file);
  expect({
    first: first.text.split("\n")[0],
    h: boxOf(kept)[3],
    widths: kept.includes(widths),
    rowsFact: kept.includes("in high"),
    second: { exit: second.exit, head: second.text.split("\n")[0] },
    closed: closed.exit,
  }).toEqual({
    first: "Saved Plum crates.pptx: 1 change written, 1 not.",
    h: rows,
    widths: true,
    rowsFact: false,
    second: { exit: 0, head: expect.stringMatching(/^Nothing to save\b/u) },
    closed: 0,
  });
});

it("keeps a text piece's line at the place a layout change moved it to, beside the colour it refused", async () => {
  const file = written("Plum rounds.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const content = /^\{[a-z0-9]+\} content · x /u;
  edit(file, 5, /^# \{/u, (l) => l.replace('layout "Title and Content"', `layout "${halves(file)}"`));
  edit(file, 5, content, (l) => l.replace(/ · words \S+ on /u, " · words 12345Z on "));
  const first = await ao("save", file);
  const left = lineOf(file, 5, / · words 12345Z on /u);
  const place = boxOf(lineOf(file, 5, /^\{[a-z0-9]+\} right · x /u));
  edit(file, 5, / · words 12345Z on /u, (l) => l.replace("words 12345Z on", "words 000000 on"));
  const second = await ao("save", file);
  expect({
    first: first.text.split("\n")[0],
    label: / left · x /u.test(left),
    // The left place is as wide as the right one, and as high, in that layout.
    size: boxOf(left).slice(2),
    second: { exit: second.exit, head: second.text.split("\n")[0] },
  }).toEqual({
    first: "Saved Plum rounds.pptx: 1 change written, 1 not.",
    label: true,
    size: place.slice(2),
    second: { exit: 0, head: expect.stringMatching(/^Nothing to save\b/u) },
  });
});

it("names a table's refused h by the height its rows take when the same save sizes its text", async () => {
  const file = written("Plum tiers.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const table = / content · table \d+ × \d+ · /u;
  const was = boxOf(lineOf(file, 4, table))[3] ?? "";
  edit(file, 4, table, (l) =>
    l.replace(` h ${was} `, " h 6.00 ").replace(/ · widths /u, " · text 10 pt · widths "),
  );
  const first = await ao("save", file);
  const refit = / table \d+ × \d+: x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+ → x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+)/u;
  const high = tableHigh(file, 4);
  const kept = lineOf(file, 4, table);
  const second = await ao("save", file);
  expect({
    said: /text set to 10 pt/u.test(first.text),
    refused: / its frame's height, so its line now shows the h its rows take$/mu.test(first.text),
    stale: first.text.includes(`its h stays ${was}`),
    frame: high.frame,
    h: boxOf(kept)[3],
    refit: refit.exec(first.text)?.[1],
    second: second.text.split("\n")[0],
  }).toEqual({
    said: true,
    refused: true,
    stale: false,
    frame: high.rows,
    h: high.rows,
    refit: high.rows,
    second: expect.stringMatching(/^Nothing to save\b/u),
  });
  expect(Number(high.rows)).toBeGreaterThan(0);
});

it("keeps a table's line at its rows' height when the h written alone is refused", async () => {
  const file = written("Plum stacks.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const table = / content · table \d+ × \d+ · /u;
  const was = boxOf(lineOf(file, 4, table))[3] ?? "";
  edit(file, 4, table, (l) => l.replace(` h ${was} `, " h 6.00 "));
  const first = await ao("save", file);
  const kept = lineOf(file, 4, table);
  const second = await ao("save", file);
  const closed = await ao("close", file);
  expect({
    first: first.text.split("\n")[0],
    h: boxOf(kept)[3],
    second: second.text.split("\n")[0],
    closed: closed.exit,
  }).toEqual({
    first: "Not saved: no line of the folder was written to Plum stacks.pptx.",
    h: was,
    second: expect.stringMatching(/^Nothing to save\b/u),
    closed: 0,
  });
});
