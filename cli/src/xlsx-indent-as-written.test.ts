// An indent is said whole by its word, `indent 2`, so a line that asks for one no cell of the workbook has is written
// as it stands, from the left where its cells are aligned to neither side; one the line states no more is taken off,
// and the side the cells are aligned to stays. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook: "Gear of the yawl" over two columns of gear and its fathoms; the folder laid out anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Pintle.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = ["A1: Gear of the yawl", "A2: Hawser", "B2: 40", "A3: Grapnel line", "B3: 25"];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

const formatOf = (file: string): string => readFileSync(join(`${file}.ao`, "format.md"), "utf8");

/** The book saved with `line` as format.md's line for A2:A3, added where it has none: the receipt and its exit. */
async function looked(file: string, line: string): Promise<{ exit: number; text: string }> {
  const kept = formatOf(file)
    .trimEnd()
    .split("\n")
    .filter((l) => !l.startsWith("A2:A3:"));
  writeFileSync(join(`${file}.ao`, "format.md"), `${[...kept, line].join("\n")}\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** "left 2 · 11": the side, the indent and the font size of cell `row`, `col`. */
function lookOf(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  return `${String(k?.align.horizontal)} ${String(k?.align.indent)} · ${String(k?.font.size)}`;
}

const refused = (text: string): string[] => text.match(/^.*(?:Not written|shown).*$/gmu) ?? [];

describe("an indent no cell of the workbook has", () => {
  it("is written from the left on the cells its line names, and the folder shows it", async () => {
    const file = await book();
    const s = await looked(file, "A2:A3: indent 2");
    expect({ exit: s.exit, refused: refused(s.text) }).toEqual({ exit: 0, refused: [] });
    expect([lookOf(file, 2, 1), lookOf(file, 3, 1), lookOf(file, 2, 2)]).toEqual([
      "left 2 · 11",
      "left 2 · 11",
      "null 0 · 11",
    ]);
    expect(formatOf(file)).toMatch(/^A2:A3: align left · indent 2$/mu);
  });

  it("is changed to another, and taken off when the line states it no more, the side kept", async () => {
    const file = await book();
    expect((await looked(file, "A2:A3: indent 2")).exit).toBe(0);
    const more = await looked(file, "A2:A3: align left · indent 3");
    expect({ exit: more.exit, refused: refused(more.text) }).toEqual({ exit: 0, refused: [] });
    expect(lookOf(file, 2, 1)).toBe("left 3 · 11");
    const off = await looked(file, "A2:A3: align left");
    expect({ exit: off.exit, refused: refused(off.text) }).toEqual({ exit: 0, refused: [] });
    expect([lookOf(file, 2, 1), lookOf(file, 3, 1)]).toEqual(["left 0 · 11", "left 0 · 11"]);
    expect(formatOf(file)).toMatch(/^A2:A3: align left$/mu);
  });

  it("is taken off by a line that comes to state a size in its place, the side kept", async () => {
    const file = await book();
    expect((await looked(file, "A2:A3: indent 2")).exit).toBe(0);
    const s = await looked(file, "A2:A3: align left · size 12");
    expect({ exit: s.exit, refused: refused(s.text) }).toEqual({ exit: 0, refused: [] });
    expect([lookOf(file, 2, 1), lookOf(file, 3, 1)]).toEqual(["left 0 · 12", "left 0 · 12"]);
    expect(formatOf(file)).toMatch(/^A2:A3: align left · size 12$/mu);
  });

  it("is refused on cells the line centres, saying it is from a side, and the centring is written", async () => {
    const file = await book();
    const s = await looked(file, "A2:A3: align center · indent 2");
    expect(s.exit).not.toBe(0);
    expect(s.text).toMatch(/"indent 2" is from a side.*align left or align right/u);
    expect(lookOf(file, 2, 1)).toBe("center 0 · 11");
  });
});
