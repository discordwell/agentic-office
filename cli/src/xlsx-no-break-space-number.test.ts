// A number pasted from a web page often ends in a no-break space (U+00A0), which makes it a text Excel reads no
// number in: TRIM and Excel's reading of a text as a number take off the 7-bit space only, so arithmetic over the
// cell shows #VALUE!. ao reads it the same way, so a formula over such a text agrees with the value Excel stored,
// and is worked out again once the number is typed over the text.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { CellValue } from "@agentic-office/contracts";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NBSP = "\u00a0";
const NO_VALUE = { error: "#VALUE!" };

/** Sheet "Thwart": two rows, the first's quantity a text that ends in a no-break space, as Excel stored it. */
function thwart(): XSheet {
  const s = new XSheet("Thwart");
  s.line(1, 1, [{ v: "Gear" }, { v: "Strakes" }, { v: "Apiece" }, { v: "Outlay" }]);
  s.line(2, 1, [{ v: "Cleat" }, { v: `7${NBSP}` }, { v: 3 }, { f: "B2*C2", v: NO_VALUE }]);
  s.line(3, 1, [{ v: "Fid" }, { v: 5 }, { v: 2 }, { f: "B3*C3", v: 10 }]);
  s.line(4, 1, [{ v: "Reckoned" }, {}, {}, { f: "D2+D3", v: NO_VALUE }]);
  return s;
}

/** The book saved after `edit` rewrote its sheet's file; the receipt. */
async function saved(edit: (text: string) => string): Promise<{ file: string; text: string }> {
  const file = bookFile("Thwart.xlsx", [thwart()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Thwart.md");
  const before = readFileSync(path, "utf8");
  const after = edit(before);
  expect(after).not.toBe(before);
  writeFileSync(path, after);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, text: r.text };
}

/** Each cell's stored value: a number, an error or a text as it is, null for none. */
function stored(file: string, cells: readonly string[]): (string | number | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((a) => {
    const v: CellValue | null | undefined = s?.cells.get(
      Number(a.slice(1)),
      a.charCodeAt(0) - 64,
    )?.cached;
    if (v === null || v === undefined) return null;
    if (v.kind === "number") return v.n;
    return v.kind === "error" ? v.e : v.kind === "text" ? v.s : String(v.b);
  });
}

describe("a number that is text because it ends in a no-break space", () => {
  it("is named in its sheet's facts, as its line shows the space as a plain one", async () => {
    const file = bookFile("Thwart.xlsx", [thwart()]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(readFileSync(join(`${file}.ao`, "sheets", "Thwart.md"), "utf8")).toContain(
      "# text, not numbers, for a no-break space (U+00A0) in each, which shows as a plain space: B2\n",
    );
  });

  it("is given in its sheet's facts the line that makes it a number, which a save takes as written", async () => {
    const LINE = "`B2: 7`";
    const { file, text } = await saved((t) => {
      expect(t).toContain(`\n# the line to add for each, which makes it a number: ${LINE}\n`);
      return `${t.trimEnd()}\n${LINE.slice(1, -1)}\n`;
    });
    expect(stored(file, ["B2", "D2", "D4"])).toEqual([7, 21, 31]);
    expect(text).not.toContain("Not written");
  });

  it("gives its formulas their values once the number is typed over it", async () => {
    const { file, text } = await saved((t) => t.replace(`'7${NBSP}`, "7"));
    expect(stored(file, ["D2", "D3", "D4"])).toEqual([21, 10, 31]);
    expect(text).not.toContain("no stored value");
  });

  it("is no number to a formula a save writes beside it, and the receipt says which form Excel reads", async () => {
    const { file, text } = await saved((t) => `${t.trimEnd()}\nE2: =B2+1\nE3: =B3+1\n`);
    expect(stored(file, ["E2", "E3"])).toEqual(["#VALUE!", 6]);
    expect(text).toContain(`Excel reads no number in "7${NBSP}" (B2); it reads "7" as one`);
  });
});
