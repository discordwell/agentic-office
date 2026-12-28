// HOUR, MINUTE and SECOND of a time typed into a sheet: the value a save stores is the part of the time as typed. A
// date and time is stored as the nearest double, which for many whole hours is a hair under the hour (07:00 on
// 12 May 2031 is 47980.291666666664); Excel takes the parts of the time rounded to the nearest second, so the hour is
// 7. The grid holds every minute of one day and the seconds around each hour and half hour of another.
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
const pad = (n: number): string => String(n).padStart(2, "0");

interface Typed {
  readonly text: string;
  /** The seconds of its day, 0 to 86399. */
  readonly secs: number;
}

/** Every minute of 12 May 2031, then the two seconds either side of each hour and half hour of 28 February 2030. */
function times(): Typed[] {
  const at = (day: string, secs: number): Typed => {
    const [h, m, s] = [Math.floor(secs / 3600), Math.floor(secs / 60) % 60, secs % 60];
    return { text: `${day} ${pad(h)}:${pad(m)}:${pad(s)}`, secs };
  };
  const out = Array.from({ length: 1440 }, (_, i) => at("2031-05-12", i * 60));
  for (let mark = 0; mark < 86400; mark += 1800)
    for (const d of [-2, -1, 1, 2])
      if (mark + d >= 0 && mark + d < 86400) out.push(at("2030-02-28", mark + d));
  return out;
}

const clock = (s: number, seconds: boolean): string =>
  `${Math.floor(s / 3600)}:${pad(Math.floor(s / 60) % 60)}${seconds ? `:${pad(s % 60)}` : ""}`;

/** Each formula, by its column, and the value it gives for a time `secs` seconds into its day. */
const COLUMNS: readonly { formula: string; part: (secs: number) => number | string }[] = [
  { formula: "=HOUR(A1)", part: (s) => Math.floor(s / 3600) },
  { formula: "=MINUTE(A1)", part: (s) => Math.floor(s / 60) % 60 },
  { formula: "=SECOND(A1)", part: (s) => s % 60 },
  { formula: "=HOUR(A1+TIME(1,0,0))", part: (s) => (Math.floor(s / 3600) + 1) % 24 },
  { formula: "=HOUR(MOD(A1,1))", part: (s) => Math.floor(s / 3600) },
  { formula: "=MINUTE(A1-TIME(0,0,1))", part: (s) => Math.floor((s + 86399) / 60) % 60 },
  { formula: '=TEXT(A1,"h:mm")', part: (s) => clock(s, false) },
  { formula: '=TEXT(A1,"h:mm:ss")', part: (s) => clock(s, true) },
  {
    formula: '=TEXT(A1,"h:mm AM/PM")',
    part: (s) => `${clock(((s + 39600) % 43200) + 3600, false)} ${s < 43200 ? "AM" : "PM"}`,
  },
];

/** The book saved after these lines were written into its one sheet's file; the stored values. */
async function saved(lines: readonly string[]): Promise<(n: number, col: number) => string> {
  const file = bookFile("Clocked.xlsx", [new XSheet("Clocked")]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets", "Clocked.md"), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  return (row, col) => {
    const v = sheet?.cells.get(row, col)?.cached;
    if (v?.kind === "number") return String(v.n);
    return v?.kind === "text" ? v.s : v == null ? "(none)" : JSON.stringify(v);
  };
}

describe("the parts of a time typed into a sheet", () => {
  it("are stored as the time was typed, for every minute of a day and the seconds around each hour", async () => {
    const typed = times();
    const column = (i: number): string => String.fromCharCode(66 + i);
    const value = await saved([
      ...typed.map((t, i) => `A${i + 1}: ${t.text}`),
      ...COLUMNS.map((c, i) => `${column(i)}1:${column(i)}${typed.length}: ${c.formula}`),
    ]);
    const got: string[] = [];
    const want: string[] = [];
    typed.forEach((t, i) =>
      COLUMNS.forEach((c, j) => {
        got.push(`${t.text} ${c.formula} → ${value(i + 1, j + 2)}`);
        want.push(`${t.text} ${c.formula} → ${c.part(t.secs)}`);
      }),
    );
    expect(got.filter((g, i) => g !== want[i])).toEqual([]);
    expect(got).toHaveLength(typed.length * COLUMNS.length);
  });

  it("carry a fraction of a second rounded to the nearest second into the minute, the hour and the day", async () => {
    const value = await saved([
      "A1: =59.6/86400",
      "A2: =(3600-0.3)/86400",
      "A3: 0.999999999",
      "A4: =65.8/86400",
      "A5: =65.2/86400",
      "B1:B5: =HOUR(A1)",
      "C1:C5: =MINUTE(A1)",
      "D1:D5: =SECOND(A1)",
    ]);
    const parts = [1, 2, 3, 4, 5].map((r) => [2, 3, 4].map((c) => value(r, c)).join(":"));
    expect(parts).toEqual(["0:1:0", "1:0:0", "0:0:0", "0:1:6", "0:1:5"]);
  });

  it("shown by TEXT with tenths of a second are left for Excel, as the engine shows none", async () => {
    const value = await saved(["A1: 2031-05-12 07:00:00", 'B1: =TEXT(A1,"mmss.0")']);
    expect(value(1, 2)).toBe("(none)");
  });
});
