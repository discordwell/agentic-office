// A band merged over a row of a list, written as a row of its own cells, is unmerged, and the receipt says so. A merge
// shows one value, so the save sent each cell to the band's first one, found that one filled, and refused the whole
// sheet for a cell that "holds "FORE"", where nothing had changed it and no word named the merge.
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

/** Sheet "Skiffs": a merged title, a header in row 3 and two bands merged over A:D, each with two rows under it. */
async function opened(): Promise<{ readonly file: string; readonly sheet: string }> {
  const s = new XSheet("Skiffs");
  s.line(1, 1, [{ v: "Skiffs mended" }]);
  s.line(3, 1, [{ v: "Skiff" }, { v: "Work" }, { v: "Hours" }, { v: "Pay" }]);
  s.line(4, 1, [{ v: "FORE" }]);
  s.line(5, 1, [{ v: "Wherry" }, { v: "Caulk" }, { v: 3 }, { v: 66 }]);
  s.line(6, 1, [{ v: "Lugger" }, { v: "Paint" }, { v: 5 }, { v: 110 }]);
  s.line(7, 1, [{ v: "AFT" }]);
  s.line(8, 1, [{ v: "Wherry" }, { v: "Rudder" }, { v: 2 }, { v: 44 }]);
  s.line(9, 1, [{ v: "Lugger" }, { v: "Tiller" }, { v: 4 }, { v: 88 }]);
  s.merges.push("A1:D1", "A4:D4", "A7:D7");
  const file = bookFile("Skiffs.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, sheet: join(`${file}.ao`, "sheets/Skiffs.md") };
}

const edit = (path: string, from: RegExp, to: string): void => {
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(from);
  writeFileSync(path, text.replace(from, to));
};

/** The merges left, and row `row`'s filled cells: "B4 Tar". */
function saved(file: string, row: number): { readonly merges: string[]; readonly cells: string[] } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  return {
    merges: (s?.merges ?? []).map((r) => `${r.top}:${r.left}-${r.right}`),
    cells: (s?.cells.row(row) ?? []).flatMap(({ at, cached: v }) =>
      v?.kind === "text" || v?.kind === "number"
        ? [`${String.fromCharCode(64 + at.col)}${at.row} ${v.kind === "text" ? v.s : v.n}`]
        : [],
    ),
  };
}

const TITLE = "1:1-4";
const AFT = "7:1-4";

describe("a merged band's row line", () => {
  it("with a value in each cell undoes that band's merge alone, and says so", async () => {
    const { file, sheet } = await opened();
    edit(sheet, /^4 \| FORE.*$/mu, "4 | Punt | Tar | 6 | 132");
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 4)).toEqual({ merges: [TITLE, AFT], cells: ["A4 Punt", "B4 Tar", "C4 6", "D4 132"] });
    expect(exit, text).toBe(0);
    expect(text).toMatch(/merge undone.*Skiffs!A4:D4/u);
  });

  it("that keeps its first cell and gives one more undoes the merge", async () => {
    const { file, sheet } = await opened();
    edit(sheet, /^4 \| FORE.*$/mu, "4 | FORE |  |  | 176");
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 4), text).toEqual({ merges: [TITLE, AFT], cells: ["A4 FORE", "D4 176"] });
  });

  it("with only its first cell changed keeps the merge", async () => {
    const { file, sheet } = await opened();
    edit(sheet, /^4 \| FORE.*$/mu, "4 | BOW");
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 4)).toEqual({ merges: [TITLE, "4:1-4", AFT], cells: ["A4 BOW"] });
    expect(text).not.toMatch(/merge/u);
  });

  it("undoes both bands' merges where both rows are written, and no mergeCells is left with none", async () => {
    const { file, sheet } = await opened();
    edit(sheet, /^A1: .*$/mu, "1 | Skiffs mended |  |  | 2025");
    edit(sheet, /^4 \| FORE.*$/mu, "4 | Punt | Tar | 6 | 132");
    edit(sheet, /^7 \| AFT.*$/mu, "7 | Punt | Oar | 1 | 22");
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 7), text).toEqual({ merges: [], cells: ["A7 Punt", "B7 Oar", "C7 1", "D7 22"] });
    expect(text).toMatch(/merges undone.*Skiffs!A1:D1, Skiffs!A4:D4, Skiffs!A7:D7/u);
  });
});

describe("a cell merged down a column", () => {
  /** Bands A2:A4 and A5:A7 over three rows each, as "Fore" and "Aft". */
  async function bands(change: (text: string) => string): Promise<{ file: string; text: string }> {
    const s = new XSheet("Skiffs");
    s.line(1, 1, [{ v: "Deck" }, { v: "Skiff" }, { v: "Hours" }]);
    ["Wherry", "Lugger", "Punt", "Wherry", "Lugger", "Punt"].forEach((v, k) =>
      s.line(k + 2, 1, [{ v: k < 3 ? "Fore" : "Aft" }, { v }, { v: k + 2 }]),
    );
    s.merges.push("A2:A4", "A5:A7");
    const file = bookFile("Skiffs.xlsx", [s]);
    await runAo(["open", file], NO_RENDERER);
    const sheet = join(`${file}.ao`, "sheets/Skiffs.md");
    writeFileSync(sheet, change(readFileSync(sheet, "utf8")));
    return { file, text: (await runAo(["save", file], NO_RENDERER)).text };
  }

  it("keeps its merge where each of its rows' lines gives the one new name", async () => {
    const { file, text } = await bands((t) => t.replaceAll("| Fore |", "| Bow |"));
    expect(saved(file, 2), text).toEqual({ merges: ["2:1-1", "5:1-1"], cells: ["A2 Bow", "B2 Wherry", "C2 2"] });
    expect(text).not.toContain("Not written");
  });

  it("loses it where its rows' lines give names of their own", async () => {
    const { file, text } = await bands((t) =>
      t.replace(/^3 \| \S+/mu, "3 | Waist").replace(/^4 \| \S+/mu, "4 | Stern"),
    );
    expect(saved(file, 3), text).toEqual({ merges: ["5:1-1"], cells: ["A3 Waist", "B3 Lugger", "C3 3"] });
  });
});

describe("one cell inside a merge typed on a line of its own", () => {
  it("is refused by the merge's name with a row line that undoes it, which then does", async () => {
    const { file, sheet } = await opened();
    writeFileSync(sheet, `${readFileSync(sheet, "utf8")}D1: 2025\n`);
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(exit).toBe(1);
    expect(saved(file, 1)).toEqual({ merges: [TITLE, "4:1-4", AFT], cells: ["A1 Skiffs mended"] });
    expect(text).toMatch(/D1 is under the merged cells A1:D1, which show only what A1 holds: write it in A1/u);
    const row = /`(1 \| [^`]*)`/u.exec(text)?.[1] ?? "";
    expect(row).toBe("1 | Skiffs mended |  |  | 2025");
    edit(sheet, /^D1: 2025$/mu, "");
    edit(sheet, /^A1: .*$/mu, row);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 1), again.text).toEqual({ merges: ["4:1-4", AFT], cells: ["A1 Skiffs mended", "D1 2025"] });
  });

  it("is refused where a range line's formula runs down across a band", async () => {
    const { file, sheet } = await opened();
    writeFileSync(sheet, `${readFileSync(sheet, "utf8")}D5:D8: =C5*22\n`);
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(saved(file, 7).merges).toContain(AFT);
    expect(text).toMatch(/D5:D8 covers part of the merged cells Skiffs!A7:D7.*leave out row 7/u);
  });
});
