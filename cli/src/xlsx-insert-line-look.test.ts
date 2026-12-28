// A row inserted under a row with a whole-row look, `2:6: italic`, takes that row's look as Excel's insert copies it,
// and a column inserted right of a column with a whole-column look, `B:B: italic`, takes that column's: the saved file
// holds the new line's own style, so a value typed anywhere in it, in this save or later, shows the look, and
// format.md reads the looked lines back as one line. A line inserted under a line with no look of its own takes none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import type { XfIndex } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Skep": a colony a row with its supers and whether it is hived, rows 2 to 6, then their sum in row 7. */
function skep(): XSheet {
  const s = new XSheet("Skep");
  s.line(1, 1, ["Colony", "Supers", "Hived"].map((v) => ({ v })));
  const rows: [string, number, string][] = [
    ["Nectar", 3, "yes"],
    ["Propolis", 2, "no"],
    ["Pollen", 4, "yes"],
    ["Smoker", 1, "no"],
    ["Waggle", 5, "yes"],
  ];
  rows.forEach(([name, n, hived], k) => s.line(k + 2, 1, [{ v: name }, { v: n }, { v: hived }]));
  s.line(7, 1, [{ v: "Brood" }, { f: "SUM(B2:B6)", v: 15 }]);
  return s;
}

/** The look lines of format.md, its `#` lines left out. */
const lookLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "format.md"), "utf8")
    .split("\n")
    .filter((l) => l !== "" && !l.startsWith("#"));

/**
 * The book saved with `looks` added to format.md, then saved again after each of `under`'s lines is put right under
 * its row's line and `end` at the sheet file's end; the second save's exit code and the file.
 */
async function inserted(
  looks: readonly string[],
  under: Readonly<Record<number, readonly string[]>>,
  end: readonly string[] = [],
): Promise<[number, string]> {
  const file = bookFile("Skep.xlsx", [skep()]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(lookLines(file)).toEqual(looks);
  const sheet = join(`${file}.ao`, "sheets", "Skep.md");
  const lines = readFileSync(sheet, "utf8").trimEnd().split("\n");
  const row = (l: string): number => Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
  const text = [...lines.flatMap((l) => [l, ...(under[row(l)] ?? [])]), ...end];
  writeFileSync(sheet, `${text.join("\n")}\n`);
  return [(await runAo(["save", file], NO_RENDERER)).exit, file];
}

/** The saved sheet's rows and columns whose own style is italic: "4", "C". */
function italicLines(file: string): { rows: string[]; cols: string[] } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  if (s === undefined) throw new Error("no sheet");
  const italic = (xf: XfIndex | null): boolean =>
    xf !== null && m.model.styles.classOf(xf)?.font?.italic === true;
  return {
    rows: [...s.rows].filter(([, p]) => italic(p.xf)).map(([n]) => String(n)),
    cols: [...s.cols].filter(([, p]) => italic(p.xf)).map(([n]) => String.fromCharCode(64 + n)),
  };
}

/** The new row's values, D4 among them, a cell the row above it does not hold. */
const SWARM = ["A4: Swarm", "B4: 2", "C4: yes", "D4: 7"];

describe("a line inserted next to a line with a whole-line look takes that look", () => {
  it("as a row under a looked row", async () => {
    const [exit, file] = await inserted(["2:6: italic"], { 3: ["insert 1 row after 3", ...SWARM] });
    expect(exit).toBe(0);
    expect(italicLines(file).rows).toEqual(["2", "3", "4", "5", "6", "7"]);
    expect(lookLines(file)).toEqual(["2:7: italic"]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });

  it("as a row under the last looked row, where a row under a plain row takes none", async () => {
    const [exit, file] = await inserted(["3:4: italic"], {
      1: ["insert 1 row after 1"],
      4: ["insert 1 row after 4"],
    });
    expect(exit).toBe(0);
    expect(italicLines(file).rows).toEqual(["4", "5", "6"]);
    expect(lookLines(file)).toEqual(["4:6: italic"]);
  });

  it("as a column right of a looked column", async () => {
    const [exit, file] = await inserted(["B:B: italic"], {}, ["insert 1 column after B"]);
    expect(exit).toBe(0);
    expect(italicLines(file).cols).toEqual(["B", "C"]);
    expect(lookLines(file)).toEqual(["B:C: italic"]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });
});
