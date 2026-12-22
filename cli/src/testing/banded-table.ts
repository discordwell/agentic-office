// A deck whose slide 2 holds a table of quays under a filled header, its rows filled by turns, and an edit of it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { expect } from "vitest";
import { ao, slidePath } from "./deck-folder.ts";
import { written } from "./files.ts";
import { bodyRows } from "./state-table.ts";

export const HEAD = "1F3B57";
export const PALE = "F4EFE6";
export const DEEP = "D9E4EC";
export const NEW = "C7D9B0";
/** `row 1 X, row 2 Y`, a row each. */
export const byRow = (...colours: readonly (string | undefined)[]): string => colours.map((c, i) => `row ${i + 1} ${c}`).join(", ");
const ROWS = ["Quay | Coils", "Tarn quay | 12", "Mole end | 7", "Weir steps | 31", "Slip foot | 5"];

/** A deck whose slide 2 holds a table of quays under a filled header, its rows in two bands by turns. */
export async function banded(facts = `cell fills ${byRow(HEAD, PALE, DEEP, PALE, DEEP)}`, rows: readonly string[] = ROWS): Promise<string> {
  const file = written("Quays.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const lines = [`# slide · layout "${layout}"`, "title: coils by quay", `content: table · ${facts}`, ...rows.map((r) => `  | ${r} |`), ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), lines.join("\n"));
  expect((await ao("save", file)).text).not.toMatch(/not written/iu);
  return file;
}

/** Slide 2's table with its line put to `line` and its rows' lines to `rows`, saved; the receipt. */
export async function edited(file: string, line: (l: string) => string, rows: (r: string[]) => string[]): Promise<string> {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const own = lines.filter((l) => /^ {2}\| /u.test(l));
  const from = lines.indexOf(own[0] ?? "");
  const before = lines.slice(0, from).map((l) => (l.includes(" content · table ") ? line(l) : l));
  writeFileSync(path, [...before, ...rows(own), ...lines.slice(from + own.length)].join("\n"));
  return (await ao("save", file)).text;
}

export const fills = (to: string) => (l: string): string => l.replace(/cell fills [^·]*?(?= ·|$)/u, `cell fills ${to}`);
export const ROW = "  | Lock side | 18 |";
const fillOf = (cell: string): string | undefined => / ([0-9A-F]{6})$/u.exec(cell)?.[1];
/** Each body row's first cell with its fill, `Tarn quay F4EFE6`, or the whole row where its cells' fills differ. */
export const bands = (file: string): string[] =>
  bodyRows(file, 2).map((r) => {
    const [a = "", b = ""] = r.split(" | ");
    return fillOf(a) === fillOf(b) ? a : r;
  });
