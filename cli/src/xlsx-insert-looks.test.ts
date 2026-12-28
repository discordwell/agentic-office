// A look line new in format.md, in a save whose sheet file inserts rows, that names the inserted rows by their new
// numbers gives those rows the look: it is read as the sheet stands once the rows are in, not as laid out, where the
// same numbers name the rows the insert moves down.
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

/** Sheet "Kites": a kite a row, its colour and the day it first flew, the days shown d-mmm-yy. */
function kites(): XSheet {
  const s = new XSheet("Kites");
  s.cols.push({ min: 3, max: 3, width: 12 });
  s.line(1, 1, ["Kite", "Hue", "Flown"].map((v) => ({ v })));
  const rows: [string, string, number][] = [
    ["Swoop", "Red", 47911],
    ["Drift", "Teal", 47916],
    ["Gust", "Gold", 47949],
    ["Lull", "Grey", 47988],
  ];
  rows.forEach(([kite, colour, day], k) =>
    s.line(k + 2, 1, [{ v: kite }, { v: colour }, { v: day, s: { numFmt: "d-mmm-yy" } }]),
  );
  return s;
}

/** Each row from 2 to 8 of the saved sheet: its column A text, then each cell's italic and number format, A to C. */
function rows(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const s = model.sheets[0];
  return [2, 3, 4, 5, 6, 7, 8].map((row) => {
    const name = s?.cells.get(row, 1)?.cached;
    const looks = [1, 2, 3].map((col) => {
      const c = s?.cells.get(row, col);
      const k = c === undefined ? undefined : model.styles.classOf(c.xf);
      const code = k?.numberFormat.code ?? "General";
      return [k?.font.italic === true ? "italic" : "", code === "General" ? "" : code]
        .filter((w) => w !== "")
        .join(" ");
    });
    return `${row} ${name?.kind === "text" ? name.s : ""} | ${looks.join(" | ")}`;
  });
}

const LOOKS = ["A5:C6: italic", "C5:C6: number m/d/yyyy"];

/** The workbook opened, `lines` written under row 4's line, the look lines added under ## Kites, saved: the receipt. */
async function saved(file: string, lines: readonly string[]): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Kites.md");
  const text = readFileSync(sheet, "utf8");
  const row4 = "4 | Gust | Gold | 2031-04-11";
  expect(text).toContain(`\n${row4}\n`);
  writeFileSync(sheet, text.replace(`\n${row4}\n`, `\n${row4}\n${lines.join("\n")}\n`));
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${LOOKS.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

/** The rows as the save should leave them: the two new kites at 5 and 6 with the look, Lull moved to 7 as it was. */
const AFTER = [
  "2 Swoop |  |  | d-mmm-yy",
  "3 Drift |  |  | d-mmm-yy",
  "4 Gust |  |  | d-mmm-yy",
  "5 Hover | italic | italic | italic m/d/yyyy",
  "6 Loop | italic | italic | italic m/d/yyyy",
  "7 Lull |  |  | d-mmm-yy",
  "8  |  |  | ",
];

describe("a look line for the rows the same save inserts", () => {
  it("lands on the rows `+ |` lines insert", async () => {
    const file = bookFile("Kites.xlsx", [kites()]);
    await saved(file, ["+ | Hover | Blue | 2031-05-02", "+ | Loop | Pink | 2031-05-07"]);
    expect(rows(file)).toEqual(AFTER);
  });

  it("lands on the rows an insert line adds, its lines right under it", async () => {
    const file = bookFile("Kites.xlsx", [kites()]);
    await saved(file, [
      "insert 2 rows after 4",
      "A5: Hover",
      "B5: Blue",
      "C5: 2031-05-02",
      "A6: Loop",
      "B6: Pink",
      "C6: 2031-05-07",
    ]);
    expect(rows(file)).toEqual(AFTER);
  });
});
