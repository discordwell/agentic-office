// A table cell the folder shows as `Lovage ¶ Betony` or `4↵12` is two paragraphs or a line break wherever its line is
// typed again: in a row or a table copied by its lines, in a new column, and on a copied slide, where words changed in
// such a cell are written too. The sign never stands on a slide as a letter.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a table with a cell of two paragraphs and one with a line break. */
async function beds(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const lines = [
    '# slide · layout "Title Only"',
    "title: Herb beds",
    "table · x 1.00 y 2.50 w 8.00 h 1.20",
    "  | Herbs | Plants |",
    "  | Lovage ¶ Betony | 4↵12 |",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Each cell of a paragraph, its words with ↵ for a line break: a table's rows, of every table in the slide's part. */
function cellsIn(file: string, slide: number): string[][][] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${slide}.xml`) : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const all = (s: string, tag: string): string[] =>
    [...s.matchAll(new RegExp(`<a:${tag}(?: [^>]*)?>.*?</a:${tag}>`, "gsu"))].map((m) => m[0]);
  const words = (p: string): string =>
    [...p.matchAll(/<a:t>([^<]*)<\/a:t>|<a:br\b/gu)].map((m) => m[1] ?? "↵").join("");
  return all(xml, "tr").map((row) => all(row, "tc").map((cell) => all(cell, "p").map(words)));
}

const HEAD = [["Herbs"], ["Plants"]];
const ROW = [["Lovage", "Betony"], ["4↵12"]];
const BED = /^ {2}\| \{[a-z0-9]+\} Lovage /u;
const bare = (l: string): string => l.replace(/\{[a-z0-9]+\} /gu, "");

it("writes a row copied from the one above it with its paragraphs and breaks, anchors kept or not", async () => {
  const file = await beds("herb rows.pptx");
  edit(file, 2, BED, (l) => [l, bare(l), l].join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(cellsIn(file, 2)).toEqual([HEAD, ROW, ROW, ROW]);
});

it("writes a new column's cells with their paragraphs and breaks", async () => {
  const file = await beds("herb columns.pptx");
  edit(file, 2, BED, (l) => `${l} Tansy ¶ Quince↵Medlar |`);
  edit(file, 2, /^ {2}\| \{[a-z0-9]+\} Herbs /u, (l) => `${l} Beside |`);
  expect((await ao("save", file)).exit).toBe(0);
  expect(cellsIn(file, 2)).toEqual([
    [...HEAD, ["Beside"]],
    [...ROW, ["Tansy", "Quince↵Medlar"]],
  ]);
});

it("writes a table copied by its lines with their paragraphs and breaks", async () => {
  const file = await beds("herb tables.pptx");
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const lines = text.split("\n");
  const from = lines.findIndex((l) => / table \d/u.test(l));
  const table = lines.slice(from, from + 3).map((l) => bare(l).replace(" y 2.50 ", " y 5.00 "));
  writeFileSync(path, [...lines.slice(0, from), ...table, ...lines.slice(from)].join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(cellsIn(file, 2)).toEqual([HEAD, ROW, HEAD, ROW]);
});

it("writes words changed in a cell of two paragraphs on a copied slide, and a paragraph more", async () => {
  const file = await beds("herb slides.pptx");
  const from = slidePath(file, 2);
  const [one, two] = ["02a.md", "02b.md"].map((x) => join(`${file}.ao`, "slides", x)) as [string, string];
  copyFileSync(from, one);
  copyFileSync(from, two);
  const typed = (path: string, words: string): void =>
    writeFileSync(path, readFileSync(path, "utf8").replace("Lovage ¶ Betony", words));
  typed(one, "Lovage ¶ Tansy");
  typed(two, "Quince ¶ Betony ¶ Medlar");
  expect((await ao("save", file)).exit).toBe(0);
  expect(cellsIn(file, 2)).toEqual([HEAD, ROW]);
  expect([cellsIn(file, 3), cellsIn(file, 4)]).toEqual([
    [HEAD, [["Lovage", "Tansy"], ["4↵12"]]],
    [HEAD, [["Quince", "Betony", "Medlar"], ["4↵12"]]],
  ]);
});
