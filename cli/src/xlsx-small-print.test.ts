// A sheet one page wide that prints too small to read has a ⚑ line in the receipt of the save that made it so: its
// scale, what sets its width, and the lines to write. Written as given, they bring the sheet to the scale the line
// names. A later save that makes it smaller says so with the scale before; a sheet the person's file prints small, and
// the save leaves as large as it was, has no such line.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { printPagesOf } from "@agentic-office/service/core/printing";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const add = (file: string, path: string, lines: readonly string[]): void =>
  writeFileSync(at(file, path), `${readFileSync(at(file, path), "utf8").trimEnd()}\n${lines.join("\n")}\n`);

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

/** The receipt's line on small print, "" for none. */
const flag = (text: string): string => /^- ⚑ .* prints too small to read.*$/mu.exec(text)?.[0] ?? "";
const NOTE = "Kept in the loft over the undercroft, each on its own peg, and counted on the first dry day after the fair. ".repeat(3).trim();

/** A new workbook, Sheet1 one page wide: tools with their counts, and where each is kept in a column 90 wide. */
async function tools(where: readonly string[] = [`C2: ${NOTE}`]): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Implements.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(at(file, "sheets/Sheet1.md"), ["A1: Tool", "B1: Count", "C1: Where", "A2: Tongs", "B2: 12", ...where, "A3: Rasps", "B3: 7", "C3: Bench"].join("\n"));
  const book = at(file, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1.*$/mu, "1. Sheet1 · one page wide"));
  add(file, "format.md", ["## Sheet1", `widths: A ${where.length === 0 ? 30 : 70} · B 12 · C ${where.length === 0 ? 20 : 90}`, "A1:C1: bold"]);
  return { file, text: await save(file) };
}

/** The percent the saved file's first sheet prints at. */
function scaleOf(file: string): number {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  return s === undefined ? Number.NaN : printPagesOf(m.model, s).scale;
}

/** The lines a flag gives for format.md. */
const formatLines = (line: string): string[] =>
  [...(/; with (.*) under ## /u.exec(line)?.[1] ?? "").matchAll(/`([^`]+)`/gu)].map((m) => m[1] ?? "");
const promised = (line: string): number => Number(/it prints (?:\d+ pages across )?at about (\d+)%$/u.exec(line)?.[1]);

describe("a sheet one page wide that prints too small to read", () => {
  it("is flagged with what sets its width, and the lines given bring it to the scale named", async () => {
    const { file, text } = await tools();
    const line = flag(text);
    expect(line).toMatch(/^- ⚑ Sheet1 prints too small to read: at about [1-4]\d% of its size, its 11 point text at about [2-5]\./u);
    expect(line).not.toContain("before this save");
    expect(line).toContain("the text of C2, which runs past column C as far as column");
    expect(formatLines(line)).toEqual([expect.stringMatching(/^widths: A \d+ · C \d+$/u), "C2: wrap"]);
    add(file, "format.md", formatLines(line));
    expect(flag(await save(file))).toBe("");
    expect(promised(line)).toBeGreaterThanOrEqual(60);
    expect(scaleOf(file)).toBe(promised(line));
  });

  it("is flagged by a later save that makes it smaller still, with the scale before", async () => {
    const { file, text } = await tools();
    add(file, "sheets/Sheet1.md", ["A4: Anvils", "B4: 2", `C4: ${NOTE} ${NOTE}`]);
    const line = flag(await save(file));
    const was = Number(/at about (\d+)% of its size/u.exec(flag(text))?.[1]);
    const [, now, before] = /at about (\d+)% of its size, about (\d+)% before this save/u.exec(line) ?? [];
    expect(Number(before)).toBe(was);
    expect(Number(now)).toBeLessThan(was);
    expect(line).toContain("the texts of C2 and C4, which run past column C");
  });

  it("is flagged after the print line that says how its long text is cut into lines, where that is the way out", async () => {
    const { file } = await tools([]);
    add(file, "sheets/Sheet1.md", [`A6: ${NOTE}`]);
    const said = (await save(file)).split("\n");
    const k = said.findIndex((l) => l.startsWith("- ⚑ Sheet1 prints too small to read"));
    expect(said[k]).toMatch(/; A6's text written in lines, as said above, makes it readable$/u);
    expect(said[k - 1]).toMatch(/^- Sheet1 prints about 1 page wide .*A6's text runs to column [A-Z]+ .*written as lines of at most \d+ characters/u);
  });

  it("prints several pages across with its first column on each, where its many columns set the width", async () => {
    const file = bookFile("Tides.xlsx", [new XSheet("Surges")]);
    await runAo(["open", file], NO_RENDERER);
    const row = (first: string, f: (k: number) => string): string => [first, ...Array.from({ length: 30 }, (_, k) => f(k))].join(" | ");
    writeFileSync(at(file, "sheets/Surges.md"), `## A1:AE4: a row a line\n1 | ${row("Wherry", (k) => `Tide ${k + 1}`)}\n${[2, 3, 4].map((r) => `${r} | ${row(`Wherry ${r}`, (k) => String(r * 100 + k))}`).join("\n")}\n`);
    const book = at(file, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Surges.*$/mu, "1. Surges · one page wide"));
    const line = flag(await save(file));
    expect(line).toContain("its 31 columns set its width");
    expect(line).toContain("with ` · prints column A at the left of each page` in place of ` · one page wide` on its line in book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace("one page wide", "prints column A at the left of each page"));
    const after = await save(file);
    expect(flag(after)).toBe("");
    expect(after).toContain(`prints about ${/it prints (\d+) pages across/u.exec(line)?.[1]} pages wide`);
  });
});

describe("a sheet the file prints small", () => {
  it("has no such line where the save leaves it as large as it was", async () => {
    const { file } = await tools();
    add(file, "sheets/Sheet1.md", ["A4: Anvils", "B4: 2", "C4: Rickyard"]);
    const text = await save(file);
    expect(text).toContain("C4 (empty) → Rickyard");
    expect(flag(text)).toBe("");
  });
});
