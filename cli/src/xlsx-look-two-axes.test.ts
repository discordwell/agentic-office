// A look line new in format.md, in a save that inserts both a column and a row, reads each axis on its own: along an
// axis where its range names only the lines the save inserts, by their new letters or numbers, it names them; along
// the other it names lines as the folder laid them out and grows with the lines inserted inside. Each result is read
// from the saved file's styles.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { columnLetters } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Dovecot": a perch a row with its squabs and twice that in rows 2 to 6, then a tally of the squabs. */
function dovecot(): XSheet {
  const s = new XSheet("Dovecot");
  s.line(1, 1, ["Perch", "Squabs", "Clutch"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["Tumbler", 3],
    ["Pouter", 2],
    ["Fantail", 1],
    ["Jacobin", 4],
    ["Owlet", 2],
  ];
  rows.forEach(([perch, n], k) =>
    s.line(k + 2, 1, [{ v: perch }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(7, 1, [{ v: "Tally" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

interface Edit {
  /** Lines put right under the line of each row named, as laid out; row 1's line is the header's. */
  readonly under: Readonly<Record<number, readonly string[]>>;
  /** Look lines added under ## Dovecot in format.md. */
  readonly looks: readonly string[];
}

/** The workbook opened, its folder edited, saved: the receipt. */
async function saved(edit: Edit): Promise<{ file: string; receipt: string }> {
  const file = bookFile("Dovecot.xlsx", [dovecot()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Dovecot.md");
  const lines = readFileSync(sheet, "utf8").trimEnd().split("\n");
  const row = (l: string): number => Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
  expect(lines.filter((l) => row(l) > 0)).toHaveLength(7);
  const out = lines.flatMap((l) => [l, ...(edit.under[row(l)] ?? [])]);
  writeFileSync(sheet, `${out.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${edit.looks.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text };
}

/** Each row of the saved sheet that has a cell with the look, its first cell's text, then those cells' letters. */
function marked(file: string, word: "italic" | "bold"): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const s = model.sheets[0];
  const [bottom, right] = [s?.used?.bottom ?? 0, s?.used?.right ?? 0];
  const has = (row: number, col: number): boolean => {
    const c = s?.cells.get(row, col);
    const font = c === undefined ? undefined : model.styles.classOf(c.xf)?.font;
    return word === "italic" ? font?.italic === true : font?.bold === true;
  };
  return Array.from({ length: bottom }, (_, k) => k + 1).flatMap((row) => {
    const cols = Array.from({ length: right }, (_, k) => k + 1).filter((col) => has(row, col));
    const name = s?.cells.get(row, 1)?.cached;
    const text = name?.kind === "text" ? name.s : "";
    const letters = cols.map((c) => columnLetters(c)).join(" ");
    return cols.length === 0 ? [] : [`${row} ${text} ${letters}`];
  });
}

/** A column put in after B and a row after 3, as one save's sheet file writes them. */
const BOTH = {
  1: ['insert 1 column after B · header "Ledge"'],
  3: ["insert 1 row after 3", "A4: Racer", "B4: 2"],
};

describe("a look line in a save that inserts a column and a row", () => {
  it("names the new column by letter and the rows as laid out, grown by the new row", async () => {
    const { file, receipt } = await saved({ under: BOTH, looks: ["C2:C6: bold"] });
    expect(marked(file, "bold")).toEqual([
      "2 Tumbler C",
      "3 Pouter C",
      "4 Racer C",
      "5 Fantail C",
      "6 Jacobin C",
      "7 Owlet C",
    ]);
    expect(receipt).toContain("format.md line 7: bold, on C2:C7, the inserted column");
  });

  it("grows a block over both, the new row's cell in the new column among its cells", async () => {
    const { file, receipt } = await saved({ under: BOTH, looks: ["A2:C6: italic"] });
    const names = ["Tumbler", "Pouter", "Racer", "Fantail", "Jacobin", "Owlet"];
    expect(marked(file, "italic")).toEqual(names.map((n, k) => `${k + 2} ${n} A B C D`));
    expect(receipt).toContain("format.md line 7: italic, on A2:D7 as the file now numbers it");
  });
});
