// TEXT's stored values: a file a viewer shows without working it out again shows TEXT() as Excel would. The expected
// texts are Excel's own, read from Excel for Mac on 2026-12-01 for 20 values in 8 codes: a half rounds away from
// zero after Excel's 15-digit step, and a negative keeps its minus unless it rounds to zero. A formula the engine
// would work out wrong holds no stored value, and the receipt says why.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const VALUES = [
  2.25, -2.25, 2.35, 0.125, 2.675, 1.005, 1234.5, -1234.5, -0.05, -0.04, -0.4, 0.05, 2.5, -2.5, 0.5,
  1.5, 0.15, 1.45, 12.345, -0.005,
];
const CODES = ["0", "#,##0", "0.0", "0.00", "0%", "0.0%", "#,##0.0", "0.000"];
const EXCEL = [
  "2|2|2.3|2.25|225%|225.0%|2.3|2.250",
  "-2|-2|-2.3|-2.25|-225%|-225.0%|-2.3|-2.250",
  "2|2|2.4|2.35|235%|235.0%|2.4|2.350",
  "0|0|0.1|0.13|13%|12.5%|0.1|0.125",
  "3|3|2.7|2.68|268%|267.5%|2.7|2.675",
  "1|1|1.0|1.01|101%|100.5%|1.0|1.005",
  "1235|1,235|1234.5|1234.50|123450%|123450.0%|1,234.5|1234.500",
  "-1235|-1,235|-1234.5|-1234.50|-123450%|-123450.0%|-1,234.5|-1234.500",
  "0|0|-0.1|-0.05|-5%|-5.0%|-0.1|-0.050",
  "0|0|0.0|-0.04|-4%|-4.0%|0.0|-0.040",
  "0|0|-0.4|-0.40|-40%|-40.0%|-0.4|-0.400",
  "0|0|0.1|0.05|5%|5.0%|0.1|0.050",
  "3|3|2.5|2.50|250%|250.0%|2.5|2.500",
  "-3|-3|-2.5|-2.50|-250%|-250.0%|-2.5|-2.500",
  "1|1|0.5|0.50|50%|50.0%|0.5|0.500",
  "2|2|1.5|1.50|150%|150.0%|1.5|1.500",
  "0|0|0.2|0.15|15%|15.0%|0.2|0.150",
  "1|1|1.5|1.45|145%|145.0%|1.5|1.450",
  "12|12|12.3|12.35|1235%|1234.5%|12.3|12.345",
  "0|0|0.0|-0.01|-1%|-0.5%|0.0|-0.005",
].map((row) => row.split("|"));

/** Sheet "Values": a header, then the values in A2:A21. */
function values(): XSheet {
  const s = new XSheet("Values");
  s.line(1, 1, [{ v: "Value" }]);
  VALUES.forEach((v, i) => s.put(i + 2, 1, { v }));
  return s;
}

/** Each formula cell of B2:I21 as "value code → stored text", or "(none)" where the save stored nothing. */
function storedTexts(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  return VALUES.flatMap((v, i) =>
    CODES.map((code, j) => {
      const c = sheet?.cells.get(i + 2, j + 2)?.cached;
      return `${v} ${code} → ${c?.kind === "text" ? c.s : "(none)"}`;
    }),
  );
}

describe("TEXT's stored values", () => {
  it("rounds and signs as Excel does, for built-in codes and other codes of digits alike", async () => {
    const file = bookFile("Values.xlsx", [values()]);
    await runAo(["open", file], { PATH: "" });
    const path = join(`${file}.ao`, "sheets/Values.md");
    const lines = CODES.map((code, j) => {
      const col = String.fromCharCode(66 + j);
      return `${col}2:${col}21: =TEXT(A2,"${code}")`;
    });
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
    expect((await runAo(["save", file], { PATH: "" })).exit).toBe(0);
    const want = VALUES.flatMap((v, i) =>
      CODES.map((code, j) => `${v} ${code} → ${EXCEL[i]?.[j] ?? ""}`),
    );
    expect(storedTexts(file)).toEqual(want);
  });
});

describe("a value the engine would work out wrong", () => {
  it("is stored as no value, with why, never as a wrong number", async () => {
    // A7:A10 hold 5, 15, 25, 35; B7:B10 hold 1, nothing, "x", 4. Excel counts one row with A >= 10 and a number in B.
    const s = new XSheet("Data");
    [5, 15, 25, 35].forEach((v, i) => s.put(7 + i, 1, { v }));
    s.put(7, 2, { v: 1 });
    s.put(9, 2, { v: "x" });
    s.put(10, 2, { v: 4 });
    const file = bookFile("Data.xlsx", [s]);
    await runAo(["open", file], { PATH: "" });
    const path = join(`${file}.ao`, "sheets/Data.md");
    writeFileSync(
      path,
      `${readFileSync(path, "utf8").trimEnd()}\nC10: =SUMPRODUCT((A7:A10>=10)*ISNUMBER(B7:B10))\n`,
    );
    const saved = await runAo(["save", file], { PATH: "" });
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const c10 = m.model.sheets[0]?.cells.get(10, 3)?.cached ?? null;
    const counted = c10?.kind === "number" && c10.n === 1;
    expect({
      wrong: c10 !== null && !counted,
      why: counted || /C10: .*ISNUMBER/u.test(saved.text),
    }).toEqual({ wrong: false, why: true });
  });
});
