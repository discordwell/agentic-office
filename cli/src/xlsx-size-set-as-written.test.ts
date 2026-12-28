// A font size is said whole by its word, `size 16`, so a line that asks for one no cell of the workbook has is
// written as it stands: a new workbook's title takes its size, and the cells beside it keep theirs. A size Excel
// does not take is refused with the sizes it does. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook: "Ledger of oars" over two columns of oars and their blades; the folder laid out anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Tholes.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = ["A1: Ledger of oars", "A2: Oarlock", "B2: Blades", "A3: Port", "B3: 4"];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The book saved with `line` added to format.md: the receipt and its exit. */
async function looked(file: string, line: string): Promise<{ exit: number; text: string }> {
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${line}\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** "bold 16" or "11": the weight and size of the font of cell `row`, `col`. */
function fontOf(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const f = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
  return `${f?.bold === true ? "bold " : ""}${String(f?.size)}`;
}

describe("a size no cell of the workbook has", () => {
  it("is written on the cells its line names, and the folder shows it", async () => {
    const file = await book();
    const s = await looked(file, "A1: bold · size 16");
    expect({ exit: s.exit, refused: s.text.match(/^.*(?:Not written|shown).*$/gmu) ?? [] }).toEqual({
      exit: 0,
      refused: [],
    });
    expect([fontOf(file, 1, 1), fontOf(file, 2, 1), fontOf(file, 3, 2)]).toEqual([
      "bold 16",
      "11",
      "11",
    ]);
    expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toMatch(
      /^A1: bold · size 16$/mu,
    );
  });

  it("is written beside a number format, which its cells keep", async () => {
    const file = await book();
    const s = await looked(file, "B3: number 0.0 · size 9");
    expect(s.exit).toBe(0);
    expect(fontOf(file, 3, 2)).toBe("9");
    expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toMatch(
      /^B3: number 0\.0 · size 9$/mu,
    );
  });

  it("is refused where Excel takes no such size, with the sizes it takes", async () => {
    const file = await book();
    const s = await looked(file, "A1: size 500");
    expect(s.exit).not.toBe(0);
    expect(s.text).toMatch(/"size 500".*a size is from 1 to 409/u);
    expect(fontOf(file, 1, 1)).toBe("11");
  });
});
