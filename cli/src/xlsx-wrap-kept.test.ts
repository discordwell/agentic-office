// A look a format line gives a cell is the agent's own: the receipt names the cell neither among those unlike their
// column nor in a `like` line for it, which would take that look off again, as it once advised taking off the wrap it
// had just advised.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LONG =
  "Burrow moved from the east bank to the west bank at the warren's request; digging moved to the week before the thaw";

/** Sheet "Change log": a header in row 3, then nine versions, each with its day, its hand and its change; D 60 wide. */
function changeLog(): XSheet {
  const s = new XSheet("Change log");
  s.cols.push({ min: 4, max: 4, width: 60 });
  s.line(3, 1, ["Version", "Date", "By", "Change"].map((v) => ({ v, s: { font: { bold: true } } })));
  for (let k = 1; k <= 9; k++)
    s.line(k + 3, 1, [
      { v: `v${k}` },
      { v: 47890 + 7 * k, s: { numFmt: "yyyy-mm-dd" } },
      { v: "TQ" },
      { v: `Tunnel ${k} widened` },
    ]);
  return s;
}

/** Whether the saved sheet's cell wraps its text. */
function wraps(file: string, row: number, col: number): boolean {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  return c !== undefined && m.model.styles.classOf(c.xf)?.align.wrap === true;
}

describe("a wrap a format line gives one cell of a column", () => {
  it("is kept, and the receipt advises no like line for it", async () => {
    const file = bookFile("Burrow.xlsx", [changeLog()]);
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets/Change log.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8")}13 | v10 | 2031-09-20 | TQ | ${LONG}\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    const looks = join(`${file}.ao`, "format.md");
    writeFileSync(looks, `${readFileSync(looks, "utf8")}D13: wrap\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    const unlike = saved.text.split("\n").find((l) => l.startsWith("- unlike the rest of their column"));
    expect({
      exit: saved.exit,
      wraps: wraps(file, 13, 4),
      named: unlike?.includes("'Change log'!D13 has the look wrap") === true,
      advice: /D\d+(?::D\d+)?: like /u.test(saved.text),
    }).toEqual({ exit: 0, wraps: true, named: false, advice: false });
  });
});
