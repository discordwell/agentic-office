// A table typed again whole, no cell of it with its anchor: each row is read as the row it stands for, so its changed
// cells are edited where they are, every look stays, and no row is lost. Where the rows have columns no heading names,
// none of them is written, and the table stays as it was. Beside rows that keep their anchors, a row is read so by its
// words or its first cell's.
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { bodyRows, rowsPut, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

const QUAYS = ["quay | boats", "north | 11", "mill | 12", "lock | 13", "pier | 14"];
const FILLS = { north: "1F5C99", mill: "C55A11", lock: "38761D", pier: "674EA7" };
const ROW = /^ {2}\| /u;

/** The table's rows typed again without an anchor, each put to `to`'s lines. */
const typed = (file: string, to: (row: string) => readonly string[]): void =>
  rowsPut(file, 2, ROW, (l) => to(l.trim().replace(/\{[a-z0-9]+\} /gu, "")).map((r) => `  ${r}`));

describe("a table typed again without its cells' anchors", () => {
  it("edits the cell that changed and keeps every row and its look", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    typed(file, (r) => [r.replace("| lock |", "| sluice |")]);
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(s.text).toMatch(/^Saved Gantry\.pptx: 1 change written\.\n- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\}: "lock" → "sluice"$/mu);
    expect(s.text).toMatch(/typed again without their anchors, are read as the rows they stand for/u);
    expect(bodyRows(file, 2)).toEqual(["north 1F5C99 | 11", "mill C55A11 | 12", "sluice 38761D | 13", "pier 674EA7 | 14"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("adds a new row where it stands, deletes a row left out and moves one typed elsewhere", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    typed(file, (r) => {
      if (r.includes("| pier |")) return [];
      if (r.includes("| north |")) return ["| lock | 13 |", r, "| dock | 20 |"];
      return r.includes("| lock |") ? [] : [r];
    });
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2)).toEqual(["lock 38761D | 13", "north 1F5C99 | 11", "dock | 20", "mill C55A11 | 12"]);
  });

  it("adds a column whose heading is new", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    typed(file, (r) => [r.replace(/ (\S+) \|$/u, (_, n: string) => (n === "boats" ? " crews | boats |" : ` 3 | ${n} |`))]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/column added after \{[a-z0-9]+\}: "crews \/ 3 \/ 3 \/ 3 \/ 3"/u);
    expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}/gu, ""))).toEqual(["north | 3 | 11", "mill | 3 | 12", "lock | 3 | 13", "pier | 3 | 14"]);
  });

  it("keeps the look of a row typed again beside rows that keep their anchors", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    rowsPut(file, 2, /^ {2}\| .*(?:mill|lock)/u, (l) => [l.replace(/\{[a-z0-9]+\} /gu, "").replace("| 13 |", "| 31 |")]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/: 2 rows of \{[a-z0-9]+\}, typed again without their anchors, are read as the rows they stand for/u);
    expect(s.text).toMatch(/: 1 change written\.\n- .*: "13" → "31"$/mu);
    expect(bodyRows(file, 2)).toEqual(["north 1F5C99 | 11", "mill C55A11 | 12", "lock 38761D | 31", "pier 674EA7 | 14"]);
  });

  it("adds a row of other words beside rows that keep their anchors, one left out gone", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    rowsPut(file, 2, /^ {2}\| .*lock/u, () => ["  | dock | 20 |"]);
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}/gu, ""))).toEqual(["north | 11", "mill | 12", "dock | 20", "pier | 14"]);
  });

  it("writes none of the rows where their columns are not the headings', and deletes none", async () => {
    const file = await stateDeck([QUAYS], FILLS);
    typed(file, (r) => [r.replace("| quay |", "| berth |").replace(/\|$/u, "| 1 | 2 |")]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/not written: no row of \{[a-z0-9]+\} keeps its cells' anchors/u);
    expect(bodyRows(file, 2)).toEqual(["north 1F5C99 | 11", "mill C55A11 | 12", "lock 38761D | 13", "pier 674EA7 | 14"]);
  });
});
