// Look words format.md shows and a save does not set alone: a line that states them as its cells have them is written,
// a line that adds one takes it from a cell that has it, and else is told that no line can. The receipt's line of
// cells unlike their column names the look each has in the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
type Font = NonNullable<XStyle["font"]>;

/** Sheet "Costs" in Arial, which the book's own font is not: a title, a header, and nine rows of items. */
function costs(): XSheet {
  const s = new XSheet("Costs");
  const arial = (more: Font = {}): Font => ({
    name: "Arial",
    size: 10,
    ...more,
  });
  s.put(1, 1, { v: "Costs", s: { font: arial({ size: 14, bold: true }) } });
  s.line(
    3,
    1,
    ["Item", "Qty", "Rate"].map((v) => ({ v, s: { font: arial({ bold: true }) } })),
  );
  for (let r = 4; r <= 12; r++)
    s.line(r, 1, [
      { v: `item ${r}`, s: { font: arial() } },
      { v: r * 100, s: { font: arial(), numFmt: "#,##0" } },
      { v: r / 100, s: { font: arial(), numFmt: "0.00%" } },
    ]);
  return s;
}

/** Opens the book, gives format.md's text to `edit`, and saves. */
async function saveLooks(
  sheets: readonly XSheet[],
  edit: (text: string) => string,
): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
  const file = bookFile("Book.xlsx", sheets);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const was = readFileSync(format, "utf8");
  const now = edit(was);
  expect(now).not.toBe(was);
  writeFileSync(format, now);
  const saved = await runAo(["save", file], NO_RENDERER);
  return { file, exit: saved.exit, text: saved.text };
}

/** The weight, size and font of cell `row`, `col` of the saved file's first sheet. */
const fontOf = (file: string, row: number, col: number): string => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const f = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
  return `${f?.bold === true ? "bold " : ""}${String(f?.size)} ${String(f?.name)}`;
};

const fillOf = (file: string, row: number, col: number): string | null => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  return c === undefined ? null : (m.model.styles.classOf(c.xf)?.fill ?? null);
};

describe("a look line's shown words", () => {
  it("writes a new line that states the size and font its cells have", async () => {
    const s = await saveLooks([costs()], (t) =>
      t.replace(/\n$/u, "\nB6: number #,##0 · fill FFC7CE · size 10 · font Arial\n"),
    );
    expect({ exit: s.exit, refused: s.text.match(/^.*shown.*$/gmu) ?? [] }).toEqual({
      exit: 0,
      refused: [],
    });
    expect(fillOf(s.file, 6, 2)).toBe("FFC7CE");
  });

  it("keeps the size and font of a line split in parts that each state them", async () => {
    const s = await saveLooks([costs()], (t) =>
      t.replace(
        /^B4:B12: number #,##0 · size 10 · font Arial$/mu,
        [
          "B4:B5: number #,##0 · size 10 · font Arial",
          "B6: number #,##0 · fill FFC7CE · size 10 · font Arial",
          "B7:B12: number #,##0 · size 10 · font Arial",
        ].join("\n"),
      ),
    );
    expect({ exit: s.exit, refused: s.text.match(/^.*shown.*$/gmu) ?? [] }).toEqual({
      exit: 0,
      refused: [],
    });
    expect(fillOf(s.file, 6, 2)).toBe("FFC7CE");
  });

  it("copies a size and font a line adds from a cell that has them, and says no line does an alignment no cell has", async () => {
    const s = await saveLooks([costs()], (t) =>
      t.replace(/\n$/u, "\nB8: bold · size 14 · font Arial\nB9: italic · align justify\n"),
    );
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(
      /^- format\.md line \d+: bold · size 14 · font Arial, size 14 on B8 copied from A1$/mu,
    );
    expect(s.text).toMatch(/^- format\.md line \d+: B9: .*"align justify".*no line does/mu);
    expect(fontOf(s.file, 8, 2)).toBe("bold 14 Arial");
  });

  it("copies a size and font a line adds from another sheet's cell that has them", async () => {
    const plain = new XSheet("Plain");
    plain.put(1, 1, { v: "Title" });
    const asked = "A1: bold · size 14 · font Arial";
    const s = await saveLooks([costs(), plain], (t) =>
      t.replace(/^## Plain$/mu, `## Plain\n${asked}`),
    );
    expect(s.exit).toBe(0);
    expect(s.text).toMatch(
      /^- format\.md line \d+: bold · size 14 · font Arial, size 14 · font Arial on A1 copied from Costs!A1 \(sheet Plain\)$/mu,
    );
    const format = join(`${s.file}.ao`, "format.md");
    expect(readFileSync(format, "utf8").split("## Plain\n")[1]).toMatch(
      /^A1: bold · size 14 · font Arial$/mu,
    );
  });
});

describe("the receipt's line of cells unlike their column", () => {
  it("names the look a cell has in the saved file", async () => {
    // B2's new look, of a date typed in a column of numbers, is first met above C2's, so a fresh read of the saved
    // file numbers the looks otherwise than the save's session did.
    const s = new XSheet("Items");
    s.line(
      1,
      1,
      ["Item", "Qty", "Rate"].map((v) => ({ v, s: { font: { bold: true } } })),
    );
    for (let r = 2; r <= 10; r++)
      s.line(r, 1, [
        { v: `item ${r}` },
        { v: r * 100, s: { numFmt: "#,##0" } },
        { v: r / 100, s: { numFmt: "0.00%", font: { italic: true } } },
      ]);
    const file = bookFile("Book.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const sheet = join(`${file}.ao`, "sheets", "Items.md");
    const was = readFileSync(sheet, "utf8");
    expect(was).toContain("\n2 | item 2 | 200 | 2.00%\n");
    writeFileSync(sheet, was.replace("\n2 | item 2 | 200 |", "\n2 | item 2 | 2031-01-05 |"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("Items!B2 has the look number yyyy-mm-dd");
  });
});
