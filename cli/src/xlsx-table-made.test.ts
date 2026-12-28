// A table a workbook's save makes, and a formula over its column written in the same save: the engine knows the
// table when it works the formulas out, so the formula's value is stored. A range made a table keeps the looks its
// cells had or were given in the same save, a header's own fill with a font colour that reads on it, and format.md
// shows the table on a line of its own, which a save takes as it stands and names when taken off.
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

/** A workbook of one empty sheet, Store, opened, with `cells` and `looks` added to its folder. */
async function made(cells: readonly string[], looks: readonly string[]): Promise<string> {
  const file = bookFile("Barn.xlsx", [new XSheet("Store")]);
  await runAo(["open", file], NO_RENDERER);
  const add = (path: string, lines: readonly string[]): void => {
    const at = join(`${file}.ao`, path);
    writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  };
  add("sheets/Store.md", cells);
  add("format.md", looks);
  return file;
}

const SACKS = [
  "A1: Crop",
  "B1: Sacks",
  "A2: Oats",
  "B2: 7",
  "A3: Rye",
  "B3: 2",
  "A4: Corn",
  "B4: 9",
  "D1: Total",
  "D2: =SUM(Harvest[Sacks])",
];

describe("a formula over the column of a table the same save makes", () => {
  it("stores its value", async () => {
    const file = await made(SACKS, ["A1:B4: table Harvest"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const d2 = m.model.sheets[0]?.cells.get(2, 4);
    expect({
      exit: saved.exit,
      formula: d2?.formula?.stored,
      value: d2?.cached,
      unvalued: saved.text.includes("no stored value"),
    }).toEqual({
      exit: 0,
      formula: "SUM(Harvest[Sacks])",
      value: { kind: "number", n: 18 },
      unvalued: false,
    });
  });
});

/** Cell `at`'s bold, fill and font colour in the saved file, and whether the colour is the cell's own. */
function lookOf(file: string, row: number, col: number): Record<string, unknown> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const s = m.model.styles;
  const k = c === undefined ? undefined : s.classOf(c.xf);
  return {
    bold: k?.font.bold,
    fill: k?.fill,
    colour: k?.font.color,
    own: c === undefined ? undefined : s.xf(c.xf)?.own.color,
  };
}

const HEAD = { bold: true, fill: "DDEBF7", colour: "000000", own: true };

describe("a range made a table", () => {
  it("keeps the header's look given in the same save, and format.md shows both lines", async () => {
    const file = await made(SACKS, ["A1:B1: bold · fill DDEBF7", "A1:B4: table Harvest"]);
    const saved = await runAo(["save", file], NO_RENDERER);
    const looks = readFileSync(join(`${file}.ao`, "format.md"), "utf8");
    expect({
      exit: saved.exit,
      a1: lookOf(file, 1, 1),
      b1: lookOf(file, 1, 2),
      look: /^A1:B1: bold · .*fill DDEBF7/mu.test(looks),
      table: /^A1:B4: table Harvest$/mu.test(looks),
    }).toEqual({ exit: 0, a1: HEAD, b1: HEAD, look: true, table: true });
  });

  it("keeps the header's look a save before gave it", async () => {
    const file = await made(SACKS.slice(0, 8), ["A1:B1: bold · fill DDEBF7"]);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "format.md");
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nA1:B4: table Harvest\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, a1: lookOf(file, 1, 1), a2: lookOf(file, 2, 1).fill }).toEqual({
      exit: 0,
      a1: HEAD,
      a2: null,
    });
  });

  it("writes only the other line a save changes beside its laid out line", async () => {
    const file = await made(SACKS, ["A1:B4: table Harvest"]);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "format.md");
    const laid = readFileSync(path, "utf8");
    writeFileSync(path, `${laid.trimEnd()}\nD1: bold\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({
      exit: saved.exit,
      laid: /^A1:B4: table Harvest$/mu.test(laid),
      one: /^Saved Barn\.xlsx: 1 change written\./u.test(saved.text),
      notWritten: saved.text.includes("Not written"),
      d1: lookOf(file, 1, 4).bold,
    }).toEqual({ exit: 0, laid: true, one: true, notWritten: false, d1: true });
  });

  it("is kept, and the line taken off named, when a save removes its line", async () => {
    const file = await made(SACKS, ["A1:B4: table Harvest"]);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "format.md");
    writeFileSync(path, readFileSync(path, "utf8").replace("A1:B4: table Harvest\n", ""));
    const saved = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    expect(saved.text).toContain(
      "a save makes a table but neither removes nor moves one: write `table Harvest` back on its line",
    );
    expect(m.model.sheets[0]?.tables.map((t) => t.name)).toEqual(["Harvest"]);
  });
});
