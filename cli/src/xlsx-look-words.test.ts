// A look word in format.md replaces the word of its kind that the range had: a fill changed on its line, or a number
// format, is the new one, not taken off. A second line for a range adds its words to the first line's, each in place
// of the word of its kind, and the receipt names the look the range has.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Reeds": a bold header filled D9E1F2, then three reeds, each cut on a day shown yyyy-mm-dd. */
function reeds(): XSheet {
  const s = new XSheet("Reeds");
  const head = { font: { bold: true }, fill: "D9E1F2" };
  s.line(1, 1, ["Reed", "Bank", "Height", "Cut"].map((v) => ({ v, s: head })));
  const rows: [string, string, number, number][] = [
    ["Sedge", "East", 1.2, 48001],
    ["Rush", "West", 0.9, 48008],
    ["Cattail", "East", 1.8, 48015],
  ];
  rows.forEach(([reed, bank, height, cut], k) =>
    s.line(k + 2, 1, [{ v: reed }, { v: bank }, { v: height }, { v: cut, s: { numFmt: "yyyy-mm-dd" } }]),
  );
  return s;
}

/** A saved cell's look: bold, its fill and its number format, as far as it has them. */
function lookOf(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  const fill = k?.fill ?? null;
  const code = k?.numberFormat.code ?? "General";
  return [
    k?.font.bold === true ? "bold" : "",
    fill === null ? "" : `fill ${fill.toUpperCase()}`,
    code === "General" ? "" : code,
  ]
    .filter((w) => w !== "")
    .join(" ");
}

/** The workbook opened, its format.md edited by `edit`, saved: the receipt, and format.md as the save laid it out. */
async function saved(edit: (text: string) => string): Promise<{ file: string; receipt: string; looks: string }> {
  const file = bookFile("Reeds.xlsx", [reeds()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "format.md");
  const text = readFileSync(path, "utf8");
  expect(text).toContain("\nA1:D1: bold · fill D9E1F2\n");
  expect(text).toContain("\nD2:D4: number yyyy-mm-dd\n");
  writeFileSync(path, edit(text));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text, looks: readFileSync(path, "utf8") };
}

describe("a look word written over one of its kind", () => {
  it("on its line, replaces it", async () => {
    const { file, looks } = await saved((t) =>
      t
        .replace("A1:D1: bold · fill D9E1F2", "A1:D1: bold · fill 1F4E79")
        .replace("D2:D4: number yyyy-mm-dd", "D2:D4: number d-mmm-yy"),
    );
    expect([lookOf(file, 1, 1), lookOf(file, 1, 4), lookOf(file, 3, 4)]).toEqual([
      "bold fill 1F4E79",
      "bold fill 1F4E79",
      "d-mmm-yy",
    ]);
    expect(looks).toContain("\nA1:D1: bold · fill 1F4E79\n");
  });

  it("on a second line for the range, replaces it and keeps the first line's other words", async () => {
    const { file, receipt, looks } = await saved((t) =>
      t.replace("A1:D1: bold · fill D9E1F2\n", "A1:D1: bold · fill D9E1F2\nA1:D1: fill 1F4E79\n"),
    );
    expect([lookOf(file, 1, 1), lookOf(file, 1, 4)]).toEqual([
      "bold fill 1F4E79",
      "bold fill 1F4E79",
    ]);
    expect(receipt).toContain("bold · fill 1F4E79");
    expect(looks).toContain("\nA1:D1: bold · fill 1F4E79\n");
  });
});
