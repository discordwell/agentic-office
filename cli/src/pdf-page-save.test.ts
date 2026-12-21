// ao save on a PDF's page-order.md: the lines' order is the pages' order, a deleted line takes its page out, a line
// ending `· turn right` turns its page as a reader sees it, and a line `page 2 of "x.pdf"` brings that page in there.
// The receipt starts with the page count; the same list again saves nothing, and ao undo takes the save back.
import { existsSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const hesper = textPdf(
  ["one", "two", "three", "four"].map((n) => ({ lines: [`Hesper page ${n}`] })),
);
const lorrin = textPdf([
  { lines: ["Lorrin insert one"] },
  { lines: ["Lorrin insert two"], size: [595, 842] },
]);

const order = (file: string): string => join(`${file}.ao`, "page-order.md");
const orderLines = (file: string): string[] =>
  existsSync(order(file)) ? folderLines(file, "page-order.md") : [];

/** page-order.md with its page lines in place of the layout's: its head comment kept. */
function writeOrder(file: string, lines: readonly string[]): void {
  const head = orderLines(file).filter((l) => l.startsWith("#"));
  rmSync(order(file), { force: true });
  writeFileSync(order(file), `${[...head, ...lines].join("\n")}\n`);
}

const pageLines = (file: string): string[] => orderLines(file).filter((l) => l.startsWith("{"));

it("writes the pages in the order page-order.md gives, taken out, turned and brought in, and undo takes it back", async () => {
  const f = besides({ "hesper.pdf": hesper, "lorrin.pdf": lorrin })["hesper.pdf"] ?? "";
  expect((await runAo(["open", f], {})).exit).toBe(0);
  const [one = "", , three = "", four = ""] = pageLines(f);
  writeOrder(f, [`${four} · turn right`, one, three, 'page 2 of "lorrin.pdf"']);
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("hesper.pdf: 4 pages.");
  expect(said.text).toContain('Taken out: its page 2, 3 words: "Hesper page two".');
  expect([1, 2, 3, 4].map((n) => pageMd(f, n).split("\n")[1])).toEqual([
    "Hesper page four",
    "Hesper page one",
    "Hesper page three",
    "Lorrin insert two",
  ]);
  const laid = pageLines(f).map((l) => l.replace(/^\{\w+\} /u, ""));
  expect(laid[0]).toMatch(/^page 1 · Letter landscape · /u);
  expect(laid[3]).toMatch(/^page 4 · A4 portrait · from "lorrin.pdf" page 2 · /u);

  const again = await runAo(["save", f], {});
  expect(again.text).toMatch(/^Nothing to save/u);

  expect((await runAo(["undo", f], {})).exit).toBe(0);
  expect([1, 2, 3, 4].map((n) => pageMd(f, n).split("\n")[1])).toEqual(
    ["one", "two", "three", "four"].map((n) => `Hesper page ${n}`),
  );
});
