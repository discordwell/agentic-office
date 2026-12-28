// Rows added to a list whose rows are shaded by turns go on with the turns, and the line that closes the list goes from
// the row that was its last to the new one that is, where each new row took the last row's shade and line. A list with
// neither gets rows like the one above, as before; one row put between two others keeps the look of the row above.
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
const NAMES = ["Teasel", "Burdock", "Clover", "Millet", "Comfrey", "Fennel"];
const SHADE = "DDE6F3";

/** Boats in rows 2 to 7, every other one shaded, a line under the last, and their total in row 8. */
function hire({ shaded = true, closed = true } = {}): string {
  const s = new XSheet("Hire");
  s.line(1, 1, ["Boat", "Days", "Rate"].map((v) => ({ v, s: { font: { bold: true } } })));
  for (const [k, name] of NAMES.entries()) {
    const last = closed && k === NAMES.length - 1;
    const look = { ...(shaded && k % 2 === 1 ? { fill: SHADE } : {}), ...(last ? { border: "bottom" as const } : {}) };
    s.line(k + 2, 1, [name, k + 2, 30 + k].map((v) => ({ v, s: look })));
  }
  s.line(8, 1, [{ v: "Total", s: { font: { bold: true } } }]);
  s.put(8, 2, { f: "SUM(B2:B7)", v: 27 });
  return bookFile("Hire.xlsx", [s]);
}

/** Each row's name, shade and the line under it in column A, once the sheet's lines went through `change` and were saved. */
async function rowsOf(file: string, change: (text: string) => string): Promise<{ text: string; rows: string[] }> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets/Hire.md");
  writeFileSync(path, change(readFileSync(path, "utf8")));
  const { exit, text } = await runAo(["save", file], NO_RENDERER);
  expect(exit, text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const cells = model.sheets[0]?.cells;
  const rows = (cells?.rowNumbers() ?? []).slice(1, -1).map((row) => {
    const c = cells?.get(row, 1);
    const look = c === undefined ? undefined : model.styles.classOf(c.xf);
    const under = c === undefined ? undefined : model.styles.xf(c.xf)?.sides.bottom?.style;
    return `${c?.input.kind === "text" ? c.input.s : ""} ${look?.fill === SHADE ? "shaded" : "plain"} ${under ?? "none"}`;
  });
  return { text, rows };
}

const NEW = ["+ | Sorrel | 9 | 41", "+ | Medlar | 3 | 28"];
const before = (row: number, lines: readonly string[]) => (t: string) => t.replace(new RegExp(`^${row} \\| `, "mu"), `${lines.join("\n")}\n${row} | `);
const plain = (name: string, line = "none"): string => `${name} plain ${line}`;
const shaded = (name: string, line = "none"): string => `${name} shaded ${line}`;

describe("rows added to a list shaded by turns with a line under its last row", () => {
  it("go on with the turns before its total, and the line goes under the new last row", async () => {
    const { text, rows } = await rowsOf(hire(), before(8, NEW));
    expect(rows).toEqual([plain("Teasel"), shaded("Burdock"), plain("Clover"), shaded("Millet"), plain("Comfrey"), shaded("Fennel"), plain("Sorrel"), shaded("Medlar", "thin")]);
    expect(text).toContain("the line under row 7, the last until now, is under row 9");
  });

  it("do so for one row too", async () => {
    const { rows } = await rowsOf(hire(), before(8, NEW.slice(0, 1)));
    expect(rows.slice(-2)).toEqual([shaded("Fennel"), plain("Sorrel", "thin")]);
  });

  it("keep the turns of the rows around two put between them, and the line where it is", async () => {
    const { text, rows } = await rowsOf(hire(), before(5, NEW));
    expect(rows).toEqual([plain("Teasel"), shaded("Burdock"), plain("Clover"), shaded("Sorrel"), plain("Medlar"), shaded("Millet"), plain("Comfrey"), shaded("Fennel", "thin")]);
    expect(text).not.toContain("the last until now");
  });

  it("take the look of the row above where the list has neither", async () => {
    const { text, rows } = await rowsOf(hire({ shaded: false, closed: false }), before(8, NEW));
    expect(rows.slice(-3)).toEqual([plain("Fennel"), plain("Sorrel"), plain("Medlar")]);
    expect(text).not.toContain("the last until now");
  });
});
