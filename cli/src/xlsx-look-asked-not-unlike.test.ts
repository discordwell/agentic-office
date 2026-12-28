// A look a look line of the save gives is what the line asked for: the receipt does not name those cells among the
// ones unlike the rest of their column, nor the `like` line that would take the look off again, whether the line
// names a row the save inserts, a whole column, or a cell of the sheet's own. The looks are read from the saved file.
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

/** Sheet "Garret": lumber a row, how much is sawn and whether it is planed, rows 2 to 6, their sum in row 7. */
function garret(): XSheet {
  const s = new XSheet("Garret");
  s.line(1, 1, ["Lumber", "Sawn", "Planed"].map((v) => ({ v })));
  const rows: [string, number, string][] = [
    ["Rafter", 4, "Yes"],
    ["Truss", 2, "Yes"],
    ["Soffit", 1, "No"],
    ["Lintel", 5, "Yes"],
    ["Sill", 2, "No"],
  ];
  rows.forEach(([name, n, planed], k) => s.line(k + 2, 1, [{ v: name }, { v: n }, { v: planed }]));
  s.line(7, 1, [{ v: "Corbel" }, { f: "SUM(B2:B6)", v: 14 }]);
  return s;
}

/** The saved cells' fonts, by address: "bold", "italic", both, or "plain". */
function fonts(file: string, ...ats: [number, number][]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return ats.map(([row, col]) => {
    const c = s?.cells.get(row, col);
    const f = c === undefined ? undefined : m.model.styles.classOf(c.xf)?.font;
    const words = [f?.bold === true ? "bold" : "", f?.italic === true ? "italic" : ""];
    return words.filter((w) => w !== "").join(" ") || "plain";
  });
}

/** The book saved after its sheet file is edited by `sheet` and `looks` go under its heading in format.md. */
async function saved(
  looks: string[],
  sheet = (t: string): string => t,
): Promise<[string, string]> {
  const file = bookFile("Garret.xlsx", [garret()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Garret.md");
  writeFileSync(path, sheet(readFileSync(path, "utf8")));
  const format = join(`${file}.ao`, "format.md");
  const text = readFileSync(format, "utf8");
  expect(text).toContain("\n## Garret\n");
  writeFileSync(format, `${text.replace(/\n+$/u, "")}\n${looks.join("\n")}\n`);
  const out = await runAo(["save", file], NO_RENDERER);
  expect(out.exit).toBe(0);
  return [out.text, file];
}

/** Whether the receipt names cells unlike the rest of their column, and advises a `like` line. */
const said = (text: string): { unlike: boolean; like: boolean } => ({
  unlike: text.includes("unlike the rest of their column"),
  like: text.includes(": like "),
});

describe("a look a look line of the save gives", () => {
  it("over a row the save inserts and a whole column, is not named unlike its column", async () => {
    const truss = "3 | Truss | 2 | Yes";
    const [text, file] = await saved(["B:B: italic", "4:4: bold"], (t) => {
      expect(t).toContain(`\n${truss}\n`);
      const run = [truss, "insert 1 row after 3", "A4: Fascia", "B4: 1", "C4: No"];
      return t.replace(`\n${truss}\n`, `\n${run.join("\n")}\n`);
    });
    const looks = fonts(file, [4, 1], [4, 2], [4, 3], [5, 2]);
    expect(looks).toEqual(["bold", "bold italic", "bold", "italic"]);
    expect(said(text)).toEqual({ unlike: false, like: false });
  });

  it("over a cell of the sheet's own, is not named as unlike its column", async () => {
    const [text, file] = await saved(["B3: bold"]);
    expect(fonts(file, [3, 2], [4, 2])).toEqual(["bold", "plain"]);
    expect(said(text)).toEqual({ unlike: false, like: false });
  });
});
