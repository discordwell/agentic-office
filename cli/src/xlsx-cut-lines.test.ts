// A workbook save whose time runs out writes part of the folder's lines and lays the folder out anew. No line it did
// not come to is left out without a word: one that names its own cell stays in the folder, for a save again to write,
// and the receipt quotes any other whole, as an insert, the row under it, a `+ |` row or a delete, and says to write it
// again. Written again as quoted, a save writes it. A look over a row the insert was to add does not go onto the old
// row of that number.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import type { Limit } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);
const ENV = { PATH: "" };
/** A limit whose time has run out: a save's first pass over the book always goes, and no other does. */
const OUT: Limit = { seconds: 600, left: () => 0 };

/** Sheet "Strata": a header and eight rows of a thing, how many and a price. */
function stock(): XSheet {
  const s = new XSheet("Strata");
  s.line(1, 1, [{ v: "thing" }, { v: "count" }, { v: "price" }]);
  for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `peg ${r}` }, { v: r * 10 }, { v: r }]);
  return s;
}

/** The workbook opened, sheets of one cell named `more` after its first; its path and its folder's files. */
async function opened(more: readonly string[] = []): Promise<{
  readonly file: string;
  readonly text: (path: string) => string;
  readonly set: (path: string, text: string) => void;
  readonly add: (path: string, lines: string) => void;
}> {
  const others = more.map((name) => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: name.toLowerCase() }]);
    return s;
  });
  const file = bookFile("Cask.xlsx", [stock(), ...others]);
  expect((await runAo(["open", file], ENV)).exit).toBe(0);
  const at = (path: string): string => join(`${file}.ao`, path);
  return {
    file,
    text: (path) => readFileSync(at(path), "utf8"),
    set: (path, text) => writeFileSync(at(path), text),
    add: (path, lines) => appendFileSync(at(path), lines),
  };
}

/** Column A of sheet "Strata" in the saved file, from row 2. */
function things(file: string): (string | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets.find((x) => x.name === "Strata");
  return (s?.cells.rowNumbers() ?? []).slice(1).map((r) => {
    const v = s?.cells.get(r, 1)?.cached;
    return v?.kind === "text" ? v.s : null;
  });
}
const PEGS = [2, 3, 4, 5, 6, 7, 8, 9].map((r) => `peg ${r}`);

/** The receipt's line on `line` of a file of the folder. */
const about = (receipt: string, line: string): string =>
  receipt.split("\n").find((l) => l.startsWith(`- ${line}: `) && l.includes("not written")) ?? "";

describe("a save whose time ran out", () => {
  it("quotes an insert, the row under it and the look over that row, to write again", async () => {
    const { file, text, set, add } = await opened();
    const rows = "insert 1 row after 4\n5 | new peg | 7 | 8\n";
    add("sheets/Strata.md", `  note on A2: checked\n${rows}`);
    set("format.md", text("format.md").replace(/^## Strata.*$/mu, (h) => `${h}\nA5:C5: bold`));
    const cut = await runAo(["save", file], ENV, OUT);
    expect(cut.exit).toBe(1);
    expect(about(cut.text, "sheets/Strata.md line 13")).toMatch(/: insert 1 row after 4: .*write it again/u);
    expect(about(cut.text, "sheets/Strata.md line 14")).toMatch(
      /: 5 \| new peg \| 7 \| 8: .*write it again, right under its insert line/u,
    );
    expect(about(cut.text, "format.md line 7")).toMatch(/under ## Strata: A5:C5: bold: .*write it again/u);
    expect(text("format.md")).not.toMatch(/^A5:C5: bold/mu);

    add("sheets/Strata.md", rows);
    const next = await runAo(["save", file], ENV);
    expect(next.exit).toBe(0);
    expect(things(file)).toEqual([...PEGS.slice(0, 3), "new peg", ...PEGS.slice(3)]);
  });

  it("quotes each new row's line and one taken out, and says where each goes", async () => {
    const { file, text, set, add } = await opened();
    set(
      "sheets/Strata.md",
      text("sheets/Strata.md")
        .replace(/^4 \| .*$/mu, (l) => `${l}\n+ | new peg | 7 | 8\n+ | last peg | 9 | 1`)
        .replace(/^7 \| .*\n/mu, ""),
    );
    add("sheets/Strata.md", "  note on A2: checked\n");
    const cut = await runAo(["save", file], ENV, OUT);
    expect(about(cut.text, "sheets/Strata.md line 7")).toMatch(
      /: \+ \| new peg \| 7 \| 8: .*write it again, below the line of row 4/u,
    );
    expect(about(cut.text, "sheets/Strata.md line 8")).toMatch(/: \+ \| last peg \| 9 \| 1: .*write it again/u);
    expect(cut.text).toMatch(/: 7 \| peg 7 \| 70 \| 7: not written, .*take it out again/u);
    expect(text("sheets/Strata.md")).toMatch(/^7 \| peg 7 \| 70 \| 7$/mu);
    expect(things(file)).toEqual(PEGS);
  });

  it("keeps a cell's line in the folder, which a save again writes, and quotes a delete", async () => {
    const { file, text, add } = await opened();
    add("book.md", "Gantry\n");
    add("sheets/Strata.md", "A11: total\ndelete rows 8 to 9\n");
    const cut = await runAo(["save", file], ENV, OUT);
    expect(about(cut.text, "sheets/Strata.md line 12")).toMatch(/stays in the folder, and a save again writes it/u);
    expect(text("sheets/Strata.md")).toMatch(/^A11: total$/mu);
    expect(about(cut.text, "sheets/Strata.md line 13")).toMatch(/: delete rows 8 to 9: .*write it again/u);
    expect(cut.text).toMatch(
      /^The lines not written, but for each to write again, are kept as you wrote them, .*: sheets\/Strata\.md\.$/mu,
    );
    await runAo(["save", file], ENV);
    expect(things(file)).toEqual([...PEGS, "total"]);
  });

  it("keeps a cell's line of a sheet the save renamed in the sheet's new file, for a save again", async () => {
    const { file, text, set, add } = await opened(["Quoin"]);
    set("book.md", text("book.md").replace(/^1\. Strata/mu, "1. Dapple"));
    add("sheets/Strata.md", "A11: total\n");
    const cut = await runAo(["save", file], ENV, OUT);
    expect(cut.exit).toBe(1);
    expect(about(cut.text, "sheets/Strata.md line 12")).toMatch(
      /: A11: total: .*the line stays in the folder, in sheets\/Dapple\.md, and a save again writes it/u,
    );
    expect(text("sheets/Dapple.md").split("\n")).toContain("A11: total");
    expect((await runAo(["save", file], ENV)).text).toMatch(/^Saved Cask\.xlsx: 1 change written\./mu);
  });

  it("quotes a line numbered as the insert would leave its row, to write again as the folder numbers it", async () => {
    const { file, text, set, add } = await opened();
    add("book.md", "Gantry\n");
    const lines = text("sheets/Strata.md").trimEnd().split("\n");
    const k = lines.findIndex((l) => l.startsWith("5 |"));
    const below = lines
      .slice(k)
      .map((l) => l.replace(/^\d+/u, (n) => String(Number(n) + 1)).replace("| peg 8 | 80", "| peg 8 | 81"));
    set(
      "sheets/Strata.md",
      `${[...lines.slice(0, k), "insert 1 row after 4", "5 | new peg | 7 | 8", ...below].join("\n")}\n`,
    );
    const cut = await runAo(["save", file], ENV, OUT);
    expect(cut.text).toMatch(
      /: 9 \| peg 8 \| 81 \| 8: not written, .*write it again in the numbers the folder shows, and save\.$/mu,
    );
    expect(text("sheets/Strata.md")).toMatch(/^8 \| peg 8 \| 80 \| 8\n9 \| peg 9 \| 90 \| 9$/mu);
  });

  it("keeps the look of an old cell in format.md, under its sheet's new name too", async () => {
    const { file, text, set } = await opened();
    set("book.md", text("book.md").replace(/^1\. Strata/mu, "1. Dapple"));
    set("format.md", text("format.md").replace(/^## Strata.*$/mu, (h) => `${h}\nA2:C2: italic`));
    const cut = await runAo(["save", file], ENV, OUT);
    expect(about(cut.text, "format.md line 7")).toMatch(/stays in the folder, and a save again writes it/u);
    expect(text("format.md")).toMatch(/^## Dapple\nA2:C2: italic$/mu);
    expect((await runAo(["save", file], ENV)).text).toMatch(/^Saved Cask\.xlsx: 1 change written\./mu);
  });

  it("keeps book.md as written where the call that moves a sheet is refused and its time then runs out", async () => {
    const { file, text, set } = await opened(["Quoin"]);
    const lines = ["1. Quoin · hidden", "2. Strata · hidden"];
    const book = text("book.md").replace(/^1\. .*\n2\. .*$/mu, lines.join("\n"));
    set("book.md", book);
    const cut = await runAo(["save", file], ENV, OUT);
    expect(cut.exit).toBe(1);
    expect(cut.text).toMatch(
      /^- book\.md: \w+ moved: not written, .*the file stays as you wrote it, and a save again writes it/mu,
    );
    expect(text("book.md")).toBe(book);
  });
});
