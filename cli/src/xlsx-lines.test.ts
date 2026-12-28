// A cell written beside a block in a workbook's folder: after the save lays the folder out again, the block takes the
// cell into its row's line, and the next save never empties it, whether the row's line was kept to fix or written
// from the model's copy before the save; the receipt says which line holds it now. Cells a range line holds, written
// back as lines of their own, are written. A reference to a column the same save inserts points at it. A note under a
// `+ |` line is the new row's.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const items = (file: string): string => join(`${file}.ao`, "sheets/Items.md");

/** What the saved file's first sheet shows at a cell, "" for an empty one. */
function shows(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  return c === undefined ? "" : cellText(c, m.model);
}

// shortColumn(5, 5): a header row, then rows 2 to 6 of units (3 × the row) and price (10 + the row mod 7), and Value.
describe("a cell written beside a block", () => {
  it("keeps its text when the save that wrote it kept its row's line to fix, and that line is fixed", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    expect(text).toMatch(/^6 \| 18 \| 16 \|/mu);
    // A formula of several values is refused, so the save keeps row 6's line as written; F6 is a new cell beside the block.
    const refused = text.replace(/^6 \| 18 \| 16 \|/mu, "6 | 18 | =IF(A2:A6>1,1,0) |");
    writeFileSync(items(file), `${refused.trimEnd()}\nF6: Helper\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.exit).toBe(1);
    expect(shows(file, 6, 6)).toBe("Helper");
    const kept = readFileSync(items(file), "utf8");
    writeFileSync(items(file), kept.replace("=IF(A2:A6>1,1,0)", "17"));
    const second = await runAo(["save", file], NO_RENDERER);
    expect(second.exit).toBe(0);
    expect([shows(file, 6, 2), shows(file, 6, 6)]).toEqual(["17", "Helper"]);
  });

  it("keeps its text when the next save is written from the model's copy of the file before the save", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    const copy = `${readFileSync(items(file), "utf8").trimEnd()}\nF6: Helper\n`;
    writeFileSync(items(file), copy);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    writeFileSync(items(file), copy.replace(/^2 \| 6 \| 12 \|/mu, "2 | 6 | 14 |"));
    const second = await runAo(["save", file], NO_RENDERER);
    const got = { exit: second.exit, b2: shows(file, 2, 2), f6: shows(file, 6, 6) };
    expect(got).toEqual({ exit: 0, b2: "14", f6: "Helper" });
  });

  it("is named in the receipt with the line that holds it now", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    writeFileSync(items(file), `${readFileSync(items(file), "utf8").trimEnd()}\nF6: Helper\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    const now = readFileSync(items(file), "utf8");
    expect(now).not.toMatch(/^F6: /mu);
    expect(now).toMatch(/^6 \|.*\| Helper$/mu);
    expect(saved.text).toMatch(/F6 now reads in its row's line/u);
  });
});

describe("a range line written back as cells of their own", () => {
  it("writes each cell's line, and empties none of them", async () => {
    const s = new XSheet("Sums");
    s.put(1, 1, { v: 3 });
    s.put(10, 2, { f: "$A$1*2", v: 6 });
    s.put(11, 2, { f: "$A$1*2", v: 6 });
    const file = bookFile("Sums.xlsx", [s]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "sheets/Sums.md");
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^B10:B11: =\$A\$1\*2/mu);
    writeFileSync(path, text.replace(/^B10:B11: .*$/mu, "B10: 10\nB11: 11"));
    const saved = await runAo(["save", file], NO_RENDERER);
    const got = { exit: saved.exit, b10: shows(file, 10, 2), b11: shows(file, 11, 2) };
    expect(got).toEqual({ exit: 0, b10: "10", b11: "11" });
  });
});

describe("a note written under a `+ |` line", () => {
  it("lands on the row that line inserts, and one naming the row above stays there", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    expect(text).toMatch(/^3 \| 9 \| 13 \|.*$/mu);
    const added = "+ | 99 | 10 |\n  note on A4: added by hand\n  note on A3: the row above";
    writeFileSync(items(file), text.replace(/^(3 \| 9 \| 13 \|.*)$/mu, `$1\n${added}`));
    const saved = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const notes = (m.model.sheets[0]?.notes ?? [])
      .map((n) => `${n.at.row}:${n.at.col} ${n.text}`)
      .toSorted();
    // Row 4 is the new row of 99 units; the old row 4, 12 units, is row 5 now.
    expect({ exit: saved.exit, a4: shows(file, 4, 1), a5: shows(file, 5, 1), notes }).toEqual({
      exit: 0,
      a4: "99",
      a5: "12",
      notes: ["3:1 the row above", "4:1 added by hand"],
    });
  });
});

describe("a reference to a column the same save inserts", () => {
  it("points at the inserted column, where the model wrote it, while the cell it is in moves", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    // D is the column the save inserts after C; as laid out, D2:D6 holds nothing. F2 moves to G2.
    const lines = ['insert 1 column after C · header "Twice" · formula =C2*2', "F2: =SUM(D2:D6)"];
    writeFileSync(
      items(file),
      `${readFileSync(items(file), "utf8").trimEnd()}\n${lines.join("\n")}\n`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const g2 = m.model.sheets[0]?.cells.get(2, 7);
    // Values 72 + 117 + 168 + 225 + 288 = 870, twice over: 1,740. A refusal shows the receipt.
    const refused = saved.exit === 0 ? "" : saved.text;
    expect({ refused, formula: g2?.formula?.stored, value: g2?.cached }).toEqual({
      refused: "",
      formula: "SUM(D2:D6)",
      value: { kind: "number", n: 1740 },
    });
  });
});
