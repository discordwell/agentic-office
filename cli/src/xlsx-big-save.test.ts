// A save of a workbook takes time with the number of its changes: a row put in between others is a change of its own,
// after which the sheet it went into is read again and no other, and the statement that closes the save works out the
// rows it shows and no more. Its receipt names the first of many such rows and counts the rest by sheet.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it, vi } from "vitest";
import type * as Context from "../../engine/service/src/core/sheet-ops/context.ts";
import type * as Sheet from "../../engine/service/src/core/sml/sheet.ts";
import { ao } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const done = { sheets: 0, labels: 0 };

vi.mock("../../engine/service/src/core/sml/sheet.ts", async (original) => {
  const real = await original<typeof Sheet>();
  return {
    ...real,
    readSheet: (...args: Parameters<typeof real.readSheet>) => {
      done.sheets++;
      return real.readSheet(...args);
    },
  };
});

vi.mock("../../engine/service/src/core/sheet-ops/context.ts", async (original) => {
  const real = await original<typeof Context>();
  return {
    ...real,
    labelOf: (...args: Parameters<typeof real.labelOf>) => {
      done.labels++;
      return real.labelOf(...args);
    },
  };
});

afterEach(removeCopies);

const SHEETS = 8;
const ROWS = 30;

/** A workbook of eight sheets, a head and thirty rows on each. */
const vats = (): string =>
  written(
    "vats.xlsx",
    writeXlsx({
      title: "Vats",
      names: [],
      date1904: false,
      sheets: Array.from({ length: SHEETS }, (_, s) => {
        const sheet = new XSheet(`Pan ${s + 1}`);
        sheet.line(1, 1, ["Vat", "Salt", "Brine"].map((v) => ({ v, s: { font: { bold: true } } })));
        for (let r = 2; r <= ROWS + 1; r++) sheet.line(r, 1, [`Vat ${s + 1}-${r}`, r * 3, r * 5].map((v) => ({ v })));
        return sheet;
      }),
    }),
  );

/** What a save did with the lines `put` gives after each row of the first sheet. */
async function saved(file: string, put: (row: number) => readonly string[]): Promise<{ sheets: number; labels: number }> {
  expect((await ao("open", file)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Pan 1.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const row = (line: string): number => Number(/^(\d+) \| Vat 1-/u.exec(line)?.[1] ?? 0);
  writeFileSync(path, lines.flatMap((l) => [l, ...(row(l) === 0 ? [] : put(row(l)))]).join("\n"));
  const before = { ...done };
  const { text, exit } = await ao("save", file);
  expect(exit, text).toBe(0);
  return { sheets: done.sheets - before.sheets, labels: done.labels - before.labels };
}

it("reads again after each row put in between others the sheet it went into and no other", { timeout: 300_000 }, async () => {
  const file = vats();
  const upTo = (last: number) => (row: number) => (row <= last ? [`+ | Tub ${row} | 7 | 8`] : []);
  const [three, twenty] = [await saved(copied(file, "three.xlsx"), upTo(4)), await saved(file, upTo(21))];
  const model = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof model === "string") throw new Error(model);
  expect(model.model.sheets[0]?.cells.get(41, 1)?.cached).toEqual({ kind: "text", s: "Tub 21" });
  expect(twenty.sheets - three.sheets).toBeLessThanOrEqual(2 * (20 - 3));
});

it("works out no more of the rows put in than the statement shows", { timeout: 300_000 }, async () => {
  const file = vats();
  const block = (count: number) => (row: number) =>
    row === 9 ? Array.from({ length: count }, (_, k) => `+ | Tub ${k + 1} | ${k + 7} | ${k + 8}`) : [];
  const [some, many] = [await saved(copied(file, "some.xlsx"), block(40)), await saved(file, block(400))];
  expect(many.labels).toBe(some.labels);
});

it("names the first rows put in of many and each that did more than move those below, and counts the rest by sheet", { timeout: 300_000 }, async () => {
  const file = vats();
  expect((await ao("open", file)).exit).toBe(0);
  for (const s of [1, 2, 3]) {
    const path = join(`${file}.ao`, "sheets", `Pan ${s}.md`);
    const lines = readFileSync(path, "utf8").split("\n");
    const put = (l: string): string[] => (/^(?:[2-9]|1\d|2[01]) \| Vat /u.test(l) ? [l, `+ | Tub ${s} | 7 | 8`] : [l]);
    writeFileSync(path, lines.flatMap(put).join("\n"));
  }
  const { text, exit } = await ao("save", file);
  expect(exit, text).toBe(0);
  const moved = (text.split("Moved with the rows and columns:\n")[1] ?? "").split("\n").filter((l) => l.startsWith("- "));
  expect(moved.filter((l) => / row \d+ inserted after row \d+ /u.test(l))).toHaveLength(12);
  for (const s of [1, 2, 3]) expect(moved.some((l) => l.startsWith(`- Pan ${s} row `)), `Pan ${s}`).toBe(true);
  const rest = moved.find((l) => l.startsWith("- and "));
  expect(rest).toMatch(/^- and 48 more, .*: \d+ on Pan 1, \d+ on Pan 2, \d+ on Pan 3$/u);
  expect(Math.max(...moved.map((l) => l.length))).toBeLessThan(400);
});
