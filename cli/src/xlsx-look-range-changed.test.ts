// A look line in format.md whose range is changed in place: the look comes off only the cells no line in the file now
// gives it, and stays on the cells the line still names, or that a `like` line gives a look. Narrowed, split in two
// with a `like` for the rest, or widened as a `like` line, the cells keep their look and the receipt says no look was
// removed from them, nor advises a line that would take it off.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const HEAD = { font: { bold: true }, fill: "D9EAD3", border: "thin" } as const;

/** Sheet "Skeps": a bold, filled, ruled header over `headed` of A1:D1; long text wrapped in A2:A4, B2:B4 as #,##0. */
function skeps(headed: number): XSheet {
  const s = new XSheet("Skeps");
  s.line(
    1,
    1,
    ["Skep", "Brood", "Wax", "Nectar"].map((v, k) => (k < headed ? { v, s: HEAD } : { v })),
  );
  ["Smoker by the north veil, quiet since the spring", "Propolis heavy on the frames", "Swarmed twice"].forEach(
    (v, k) => {
      s.put(k + 2, 1, { v, s: { wrap: true } });
      s.put(k + 2, 2, { v: 1200 * (k + 1), s: { numFmt: "#,##0" } });
    },
  );
  return s;
}

/** The book opened and format.md's `from` line put as `to`, then saved: the receipt. */
async function saved(headed: number, from: string, to: string): Promise<[string, string]> {
  const file = bookFile("Skeps.xlsx", [skeps(headed)]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  const text = readFileSync(path, "utf8");
  expect(text).toContain(`\n${from}\n`);
  writeFileSync(path, text.replace(`\n${from}\n`, `\n${to}\n`));
  return [file, (await savedByCommand(file)).text];
}

/** Each named cell's look in the saved file: bold, its fill, border, wrap, and its number format. */
function looksOf(file: string, ...at: string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return at.map((a) => {
    const c = s?.cells.get(Number(a.slice(1)), a.charCodeAt(0) - 64);
    const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
    if (k === undefined) return "";
    const words = [
      k.font.bold ? "bold" : "",
      k.fill === null ? "" : `fill ${k.fill}`,
      k.border ? "border" : "",
      k.align.wrap ? "wrap" : "",
      k.numberFormat.code === "General" ? "" : k.numberFormat.code,
    ];
    return words.filter((w) => w !== "").join(" ");
  });
}

const HEADER = "bold · fill D9EAD3 · border";

describe("a look line whose range is changed in place", () => {
  it("split in two, the second part a like line, keeps the look on both parts", async () => {
    const [file, receipt] = await saved(4, `A1:D1: ${HEADER}`, `A1:C1: ${HEADER}\nD1: like A1`);
    expect(receipt).not.toContain("removed");
    expect(receipt).not.toContain("Not written");
    const head = "bold fill D9EAD3 border";
    expect(looksOf(file, "A1", "B1", "C1", "D1")).toEqual([head, head, head, head]);
  });

  it("widened as a like line, gives the new cell the look and says nothing was removed", async () => {
    const [file, receipt] = await saved(3, `A1:C1: ${HEADER}`, "A1:D1: like A1");
    expect(receipt).not.toContain("removed");
    expect(receipt).not.toContain("Not written");
    const head = "bold fill D9EAD3 border";
    expect(looksOf(file, "A1", "C1", "D1")).toEqual([head, head, head]);
  });

  it("narrowed, takes the look off only the cells it no longer names, and says which", async () => {
    const [file, receipt] = await saved(4, "A2:A4: wrap", "A2:A3: wrap");
    expect(receipt).toContain("A4: wrap removed");
    expect(receipt).not.toMatch(/line \d+: wrap removed/u);
    expect(looksOf(file, "A2", "A3", "A4")).toEqual(["wrap", "wrap", ""]);
  });

  it("narrowed, keeps a number format a save set on the cells it still names", async () => {
    const [file] = await saved(4, "B2:B4: number #,##0", "B2:B4: number 0.0");
    expect(looksOf(file, "B2", "B4")).toEqual(["0.0", "0.0"]);
    const path = join(`${file}.ao`, "format.md");
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace("\nB2:B4: number 0.0\n", "\nB2:B3: number 0.0\n"));
    await savedByCommand(file);
    expect(looksOf(file, "B2", "B3", "B4")).toEqual(["0.0", "0.0", ""]);
  });
});
