// Two lists typed side by side, each under a heading of its own, share their row numbers. Each goes in the columns its
// heading names. A list that clashes with another is not written, and the folder keeps it under the heading it was typed
// under: put in the other's place, a second save would write it over the cells that stand there.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");
const sheet = (file: string): string => readFileSync(sheetPath(file), "utf8");
const write = (file: string, lines: readonly string[]): void => writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
const add = (file: string, lines: readonly string[]): void => writeFileSync(sheetPath(file), `${sheet(file)}${lines.join("\n")}\n`);

const head = (area: string, a: string, z: string): string => `## ${area}: a row a line, its cells in columns ${a} to ${z} · header row 1`;
const SKIFFS = ["1 | Skiff | Oars", "2 | Beech | 4", "3 | Cedar | 6", "4 | Hazel | 8"];
const COVES = ["1 | Cove | Skiffs", "2 | Neap | 2", "3 | Slack | 1", "4 | Tallow | 3"];
const JETTIES = ["1 | Jetty | Cleats", "2 | Bowsprit | 5", "3 | Gully | 7", "4 | Tiller | 9"];

async function empty(): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Skiffs.xlsx");
  await runAo(["new", file], NO_RENDERER);
  return file;
}
const save = (file: string) => runAo(["save", file], NO_RENDERER);

/** Each filled cell of the saved file: its formula, or what it holds. */
function cells(file: string): Record<string, string | number> {
  const read = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof read === "string") throw new Error(read);
  const [s] = read.model.sheets;
  const out: Record<string, string | number> = {};
  for (const c of s?.cells.rowNumbers().flatMap((row) => s.cells.row(row)) ?? []) {
    const { input: i, at } = c;
    if (i.kind === "empty") continue;
    const key = `${String.fromCharCode(64 + at.col)}${at.row}`;
    out[key] = c.formula !== null ? `=${c.formula.stored}` : i.kind === "number" ? i.n : i.kind === "text" ? i.s : i.kind;
  }
  return out;
}

const listAt = (left: string, right: string, lines: readonly string[]): Record<string, string | number> =>
  Object.fromEntries(
    lines.flatMap((l) => {
      const [row, a = "", b = ""] = l.split(" | ");
      return [[`${left}${row}`, a], [`${right}${row}`, /^\d+$/u.test(b) ? Number(b) : b]];
    }),
  );
const BOTH = { ...listAt("A", "B", SKIFFS), ...listAt("D", "E", COVES) };

/** Saves again with nothing changed: the file holds what it held. */
async function again(file: string): Promise<void> {
  const was = cells(file);
  await save(file);
  expect(cells(file)).toEqual(was);
}

describe("lists side by side, each under a heading of its own", () => {
  it("go in the columns their headings name, on a new sheet", async () => {
    const file = await empty();
    write(file, ["# Sheet1", head("A1:B4", "A", "B"), ...SKIFFS, "", head("D1:E4", "D", "E"), ...COVES, "", head("G1:H4", "G", "H"), ...JETTIES]);
    const r = await save(file);
    expect(r.exit, r.text).toBe(0);
    expect(cells(file)).toEqual({ ...BOTH, ...listAt("G", "H", JETTIES) });
    await again(file);
  });

  it("go there on a sheet that has the first, whichever stands first in the file", async () => {
    for (const first of [true, false]) {
      const file = await empty();
      write(file, [head("A1:B4", "A", "B"), ...SKIFFS]);
      expect((await save(file)).exit).toBe(0);
      const mine = [head("D1:E4", "D", "E"), ...COVES];
      if (first) write(file, [...mine, ...sheet(file).split("\n").slice(1)]);
      else add(file, mine);
      const r = await save(file);
      expect(r.exit, r.text).toBe(0);
      expect(cells(file)).toEqual(BOTH);
      await again(file);
    }
  });

  it("go there under a heading that gives the range alone, and with no heading over the first", async () => {
    for (const [one, two] of [["## A1:B4", "## D1:E4"], ["", "## D1:E4: a row a line"]] as const) {
      const file = await empty();
      write(file, [one, ...SKIFFS, "", two, ...COVES]);
      const r = await save(file);
      expect(r.exit, r.text).toBe(0);
      expect(r.text).not.toContain("kept by no save");
      expect(cells(file)).toEqual(BOTH);
    }
  });

  it("go there with lines for the rows of the first taken out, which keep what they hold", async () => {
    const file = await empty();
    write(file, [head("A1:B4", "A", "B"), ...SKIFFS]);
    await save(file);
    write(file, [head("D1:E4", "D", "E"), ...COVES]);
    const r = await save(file);
    expect(cells(file)).toEqual(BOTH);
    expect(r.text).toContain('A1 ("Skiff"), B1 ("Oars") keep what they hold');
  });

  it("take a longer second list, its range line and its `+ |` row", async () => {
    const file = await empty();
    write(file, [
      head("A1:B4", "A", "B"),
      ...SKIFFS,
      head("D1:F6", "D", "F"),
      "F2:F6: =E2*3",
      "1 | Cove | Skiffs | Tripled",
      "2 | Neap | 2 | →",
      "3 | Slack | 1 | →",
      "4 | Tallow | 3 | →",
      "5 | Bowsprit | 4 | →",
      "6 | Gully | 5 | →",
      head("H1:I2", "H", "I"),
      ...JETTIES.slice(0, 2),
      "+ | Gully | 7",
    ]);
    const r = await save(file);
    expect(r.exit, r.text).toBe(0);
    const tripled = Object.fromEntries([2, 3, 4, 5, 6].map((n) => [`F${n}`, `=E${n}*3`]));
    expect(cells(file)).toEqual({
      ...BOTH, ...listAt("H", "I", JETTIES.slice(0, 3)), ...tripled, F1: "Tripled", D5: "Bowsprit", E5: 4, D6: "Gully", E6: 5,
    });
  });
});

describe("a list no save writes", () => {
  it("under the first one's range stays under its heading, and a second save writes none of it", async () => {
    const file = await empty();
    write(file, [head("A1:B4", "A", "B"), ...SKIFFS, "", head("A1:B4", "A", "B"), ...COVES]);
    const r = await save(file);
    expect(r.exit).toBe(1);
    expect(r.text).toContain('lines 8 to 11 are not written, as line 2 gives A1 "Skiff" and line 8 "Cove"');
    expect(r.text).toContain("`## D1:E4: a row a line`");
    const text = sheet(file);
    for (const [k, l] of [...SKIFFS, ...COVES].entries()) expect(text.split("\n").indexOf(l), text).toBeGreaterThan(k);
    expect(text.indexOf(SKIFFS[3] ?? "")).toBeLessThan(text.indexOf(COVES[0] ?? ""));
    await again(file);
    expect((await save(file)).exit).toBe(1);
    // The heading set right, the list goes in.
    writeFileSync(sheetPath(file), sheet(file).replace(/## A1:B4([^#]*)$/u, "## D1:E4$1").replace(/(## D1:E4.*)columns A to B/u, "$1columns D to E"));
    const fixed = await save(file);
    expect(fixed.exit, fixed.text).toBe(0);
    expect(cells(file)).toEqual(BOTH);
  });

  it("over a column of the first is not written in part", async () => {
    const file = await empty();
    write(file, [head("A1:B4", "A", "B"), ...SKIFFS, "", head("B1:C4", "B", "C"), ...COVES]);
    const r = await save(file);
    expect(r.exit).toBe(1);
    expect(cells(file)).toEqual(listAt("A", "B", SKIFFS));
    await again(file);
  });

  it("for a cell too many in a row keeps that row beside its own list alone", async () => {
    const file = await empty();
    write(file, [head("A1:B4", "A", "B"), ...SKIFFS, "", head("D1:E4", "D", "E"), ...COVES.slice(0, 3), "4 | Tallow | 3 | Mizzen"]);
    const r = await save(file);
    expect(r.exit).toBe(1);
    expect(r.text).toContain('it would put "Mizzen" in F4 beside them');
    const { D4: _d, E4: _e, ...rest } = BOTH as Record<string, string | number>;
    expect(cells(file)).toEqual(rest);
    await again(file);
    writeFileSync(sheetPath(file), sheet(file).replace("4 | Tallow | 3 | Mizzen", "4 | Tallow | 3"));
    expect((await save(file)).exit).toBe(0);
    expect(cells(file)).toEqual(BOTH);
  });
});

describe("a cell a save refuses beside another list", () => {
  it("waits on a line of its own, and the other list keeps its cells", async () => {
    for (const [line, bad, at] of [["2 | Neap | 2", "2 | Neap | =SUM(", "E2"], ["2 | Beech | 4", "2 | Beech | =SUM(", "B2"]] as const) {
      const file = await empty();
      const all = [head("A1:B4", "A", "B"), ...SKIFFS, "", head("D1:E4", "D", "E"), ...COVES];
      write(file, all.map((l) => (l === line ? bad : l)));
      const r = await save(file);
      expect(r.exit).toBe(1);
      const { [at]: _, ...rest } = BOTH as Record<string, string | number>;
      expect(cells(file)).toEqual(rest);
      await again(file);
      writeFileSync(sheetPath(file), sheet(file).replace("=SUM(", String((BOTH as Record<string, string | number>)[at])));
      const fixed = await save(file);
      expect(fixed.exit, fixed.text).toBe(0);
      expect(cells(file)).toEqual(BOTH);
    }
  });
});

describe("a second line for one cell", () => {
  it("is not written over the first by the next save", async () => {
    for (const lines of [
      ["A1: Skiff", "A1: Cove", "B1: Oars"],
      ["A1: Skiff", "  note on A1 by Pim: Dry", "  note on A1 by Pim: Wet"],
      [head("A1:B4", "A", "B"), ...SKIFFS, "B2: 40", "B2: 41"],
      ["1 | Skiff | Oars", "2 | Beech | 4", "1 | Cove | Skiffs", "2 | Neap | 2"],
    ]) {
      const file = await empty();
      write(file, lines);
      const r = await save(file);
      expect(r.exit, r.text).toBe(1);
      const [was, text] = [cells(file), sheet(file)];
      const next = await save(file);
      expect(cells(file), text).toEqual(was);
      expect(next.text, text).not.toMatch(/changes? written/u);
      expect(sheet(file)).toContain(text.includes("note on") ? "Dry" : "");
    }
  });
});
