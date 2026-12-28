// TEXT of a time by the codes people write: "hh:mm", "[h]:mm", "h:mm AM/PM" with an hour of two digits, "mm:ss", a date
// and a time together, and words between the parts. A save stores the text Excel shows, so a viewer that does not
// recalculate shows it too; a time code ao does not work out is told what a time code may hold.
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

/** The book saved after these lines were written into its one sheet's file: the receipt and the stored values. */
async function saved(lines: readonly string[]) {
  const file = bookFile("Penstock.xlsx", [new XSheet("Penstock")]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets", "Penstock.md"), `${lines.join("\n")}\n`);
  const save = await runAo(["save", file], NO_RENDERER);
  expect(save.exit, save.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  const value = (row: number, col: number): string => {
    const v = sheet?.cells.get(row, col)?.cached;
    if (v?.kind === "text") return v.s;
    return v == null ? "(none)" : JSON.stringify(v);
  };
  return { text: save.text, value };
}

/** Each formula beside the text Excel shows for it. */
const CASES: readonly (readonly [input: string, code: string, shown: string])[] = [
  ["09:05", "hh:mm", "09:05"],
  ["14:30:20", "hh:mm:ss", "14:30:20"],
  ["14:30:20", "hh:mm AM/PM", "02:30 PM"],
  ["00:07", "hh:mm AM/PM", "12:07 AM"],
  ["12:00", "h.mm AM/PM", "12.00 PM"],
  ["14:30:20", "mm:ss", "30:20"],
  ["14:30:20", "hh", "14"],
  ["14:30:20", 'hh""h""mm', "14h30"],
  ["=31.5/24", "[h]:mm", "31:30"],
  ["=100.25/24", "[hh]:mm:ss", "100:15:00"],
  ["=1.5/24", "[m]", "90"],
  ["2031-05-12 07:00:00", "hh:mm", "07:00"],
  ["2031-05-12 07:00:00", "[h]:mm", "1151527:00"],
  ["2031-05-12 07:00:00", "dd/mm/yyyy hh:mm", "12/05/2031 07:00"],
  ["2031-05-12 07:00:00", "ddd d mmm, h.mm", "Mon 12 May, 7.00"],
  ["2031-05-12 07:00:00", "hh:mm mm/yy", "07:00 05/31"],
  // 47980 is 12 May 2031: the last half second of it is the next midnight, each part being of the nearest second.
  ["=47980+86399.7/86400", "d mmm hh:mm:ss", "13 May 00:00:00"],
  ["", "hh:mm", "00:00"],
  ["'by hand", "hh:mm", "by hand"],
  ["", "h:mm", "0:00"],
  ["TRUE", "hh:mm", "TRUE"],
  ["TRUE", "h:mm AM/PM", "TRUE"],
  ["FALSE", "d mmm yyyy", "FALSE"],
  ["FALSE", "0.00", "FALSE"],
  ["TRUE", "@", "TRUE"],
  ["TRUE", "General", "TRUE"],
  ["12.5", "General", "12.5"],
  ["12.5", "@", "12.5"],
  ["=1/3", "@", "0.333333333333333"],
];

describe("TEXT of a time", () => {
  it("stores the text Excel shows, by each code of a time's parts", async () => {
    const { value, text } = await saved(
      CASES.flatMap(([input, code], k) => [
        ...(input === "" ? [] : [`A${k + 1}: ${input}`]),
        `B${k + 1}: =TEXT(A${k + 1},"${code}")`,
      ]),
    );
    const got = CASES.map(([input, code], k) => [input, code, value(k + 1, 2)]);
    expect(got).toEqual(CASES);
    expect(text).not.toContain("hold no stored value");
  });

  it("is right for the seconds around every half hour of a day, and past a day by [h]", async () => {
    const marks = Array.from({ length: 48 }, (_, i) => i * 1800).flatMap((m) => [m, m + 1, m + 1799]);
    const two = (n: number): string => String(n).padStart(2, "0");
    const { value } = await saved([
      ...marks.map((s, i) => `A${i + 1}: =${s}/86400`),
      `B1:B${marks.length}: =TEXT(A1,"hh:mm:ss")`,
      `C1:C${marks.length}: =TEXT(A1+2,"[h]:mm")`,
    ]);
    const got = marks.map((_, i) => `${value(i + 1, 2)} ${value(i + 1, 3)}`);
    const want = marks.map((s) => {
      const [h, m] = [Math.floor(s / 3600), two(Math.floor(s / 60) % 60)];
      return `${two(h)}:${m}:${two(s % 60)} ${h + 48}:${m}`;
    });
    expect(got).toEqual(want);
  });

  it("of a time below zero is the error Excel gives", async () => {
    const { value } = await saved(["A1: 09:05", 'B1: =IFERROR(TEXT(0-A1,"hh:mm"),"below zero")']);
    expect(value(1, 2)).toBe("below zero");
  });

  it.each(["h:mm", "h:mm:ss", "h:mm AM/PM", "h:mm am/pm", "[h]:mm:ss", "m/d/yyyy h:mm"])(
    "of a time below zero is the error Excel gives by %s, and the receipt says how to write a night shift",
    async (code) => {
      const { value, text } = await saved([
        "A1: 22:00",
        "B1: 06:00",
        `C1: =TEXT(B1-A1,"${code}")`,
        'D1: =TEXT(MOD(B1-A1,1),"h:mm")',
      ]);
      expect(value(1, 3)).toBe(JSON.stringify({ kind: "error", e: "#VALUE!" }));
      expect(value(1, 4)).toBe("8:00");
      expect(text).toContain(`write TEXT(MOD(B1-A1,1),"${code}")`);
    },
  );

  it('by "@" of a number Excel may write as 3.3E-05 is left for Excel, and so is what reads it', async () => {
    const { value, text } = await saved(["A1: =1/30000", 'B1: =TEXT(A1,"@")', 'C1: =B1&"!"']);
    expect([value(1, 2), value(1, 3)]).toEqual(["(none)", "(none)"]);
    expect(text).toContain('write it by a code, as TEXT(A2,"#,##0") or TEXT(A2,"0.000000")');
  });

  it.each(["0.00E+00", "# ?/?"])("by %s is left for Excel, which ao does not work out", async (code) => {
    const { value, text } = await saved(["A1: 1.5", `B1: =TEXT(A1,"${code}")`]);
    expect(value(1, 2)).toBe("(none)");
    expect(text).toContain(`TEXT with the format code "${code}", which ao does not work out`);
  });

  it("by a code with tenths of a second is left for Excel, with what a time code may hold", async () => {
    const { value, text } = await saved(["A1: 09:05", 'B1: =TEXT(A1,"hh:mm:ss.0")']);
    expect(value(1, 2)).toBe("(none)");
    expect(text).toMatch(/TEXT with the time code "hh:mm:ss\.0".*as "hh:mm", "\[h\]:mm"/u);
    expect(text).not.toContain("a code of zeros");
  });
});
