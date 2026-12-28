// Times and dates typed as text, read by formulas a save writes: each formula holds the value Excel shows, and the
// receipt says why one shows an error. Excel reads a time before am or pm only after a space, so "7:00pm" is no time to
// it and "7:00 pm" is; a US English Excel reads 14/12/2026 as no date, and a day-first one does
// (engine/contracts/fixtures/sheet/excel-text-readings.tsv). A value ao cannot vouch for is left for Excel.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { CellValue } from "@agentic-office/contracts";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Stints": who, and when each stint was over, typed as text. */
function stints(over: readonly string[] = ["7pm", "4pm", "19:00"]): XSheet {
  const s = new XSheet("Stints");
  s.line(1, 1, [{ v: "Name" }, { v: "Over" }, { v: "As time" }, { v: "Hours" }]);
  ["Ysolde", "Tamsin", "Oriel"].forEach((who, i) =>
    s.line(i + 2, 1, [{ v: who }, { v: over[i] ?? "" }]),
  );
  s.line(5, 1, [{ v: "Total" }]);
  return s;
}
const ATTACHED = ["7:00pm", "4:00pm", "19:00"];

/** The book saved after these lines were added to its sheet's file; the receipt. */
async function saved(
  name: string,
  sheet: XSheet,
  lines: readonly string[],
): Promise<{ file: string; text: string }> {
  const file = bookFile(name, [sheet]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", `${sheet.name}.md`);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, text: r.text };
}

/** Each cell's stored value: a number to four places, an error or a text as it is, null for none. */
function stored(file: string, cells: readonly string[]): (string | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((a) => {
    const v: CellValue | null | undefined = s?.cells.get(
      Number(a.slice(1)),
      a.charCodeAt(0) - 64,
    )?.cached;
    if (v === null || v === undefined) return null;
    if (v.kind === "number") return v.n.toFixed(4);
    return v.kind === "error" ? v.e : v.kind === "text" ? v.s : String(v.b);
  });
}

const HOURS = ["D2", "D3", "D4", "D5"];

describe("hours worked out from times typed as text", () => {
  it("are errors where a formula turns the text into 7:00pm, as in Excel, and the receipt says why", async () => {
    const { file, text } = await saved("Stints.xlsx", stints(), [
      'C2:C4: =SUBSTITUTE(B2,"pm",":00pm")',
      "D2:D4: =TIMEVALUE(C2)*24",
      "D5: =SUM(D2:D4)",
    ]);
    expect(stored(file, HOURS)).toEqual(["#VALUE!", "#VALUE!", "19.0000", "#VALUE!"]);
    expect(text).toContain(
      'Stints!D2 #VALUE! =TIMEVALUE(C2)*24 (Excel reads no time in "7:00pm" (C2); it reads "7:00 pm" as one)',
    );
  });

  it("are errors where the text is made inside the formula that reads it", async () => {
    const { file, text } = await saved("Stints.xlsx", stints(), [
      'D2:D4: =TIMEVALUE(SUBSTITUTE(B2,"pm",":00pm"))*24',
      "D5: =SUM(D2:D4)",
    ]);
    expect(stored(file, HOURS)).toEqual(["#VALUE!", "#VALUE!", "19.0000", "#VALUE!"]);
    expect(text).toContain('(Excel reads no time in "7:00pm"; it reads "7:00 pm" as one)');
  });

  it("are worked out where the formula makes the form Excel reads", async () => {
    const { file } = await saved("Stints.xlsx", stints(), [
      'D2:D4: =TIMEVALUE(SUBSTITUTE(B2,"pm"," pm"))*24',
      "D5: =SUM(D2:D4)",
    ]);
    expect(stored(file, HOURS)).toEqual(["19.0000", "16.0000", "19.0000", "54.0000"]);
  });

  it("are errors where a function that takes a number reads 7:00pm, as in Excel", async () => {
    const { file } = await saved("Stints.xlsx", stints(ATTACHED), ["D2:D4: =HOUR(B2)"]);
    expect(stored(file, ["D2", "D3", "D4"])).toEqual(["#VALUE!", "#VALUE!", "19.0000"]);
  });

  it("are left for Excel where a function ao does not know to take a number reads the text", async () => {
    const { file, text } = await saved("Stints.xlsx", stints(ATTACHED), ["D2:D4: =SIN(B2)"]);
    expect(stored(file, ["D2", "D3", "D4"])).toEqual([null, null, null]);
    expect(text).toMatch(
      /no stored value now: .*Stints!D2, Stints!D3, Stints!D4: it hands a text to SIN/u,
    );
  });
});

/** Sheet "Tallies": dates typed as text, the first day first. */
function tallies(): XSheet {
  const s = new XSheet("Tallies");
  s.line(1, 1, [{ v: "Written" }, { v: "Seven days on" }]);
  s.line(2, 1, [{ v: "14/12/2026" }]);
  s.line(3, 1, [{ v: "3/4/2026" }]);
  return s;
}

describe("a date typed as text, day first", () => {
  it("is no date to a US English Excel, and the receipt says the value depends on the reader's region", async () => {
    const { file, text } = await saved("Tallies.xlsx", tallies(), ["B2:B3: =A2+7"]);
    // 3/4/2026 is 4 March to a US English Excel: serial 46085.
    expect(stored(file, ["B2", "B3"])).toEqual(["#VALUE!", "46092.0000"]);
    expect(text).toContain(
      'Tallies!B2 #VALUE! =A2+7 (Excel reads no number in "14/12/2026" (A2); it reads "12/14/2026" as one)',
    );
    expect(text).toMatch(
      /Tallies!B2 and Tallies!B3 read "14\/12\/2026", a date in numbers, .*their values depend on the reader's region/u,
    );
  });
});
