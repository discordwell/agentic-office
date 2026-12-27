// ao check on a sheet put into a workbook whose totals are typed numbers under the rows they add up.
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { isTold } from "@agentic-office/service/ao/check";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet `name`: what four boats brought in, crates and pounds, with `total` in the row under them. */
function catches(name: string, ...total: XCell[]): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Boat" }, { v: "Crates" }, { v: "Pounds" }]);
  [["Curlew", 14, 120.5], ["Dunlin", 9, 80.25], ["Teal", 21, 199.1], ["Eider", 6, 44.15]].forEach(([boat = "", crates = 0, pounds = 0], i) => s.line(i + 2, 1, [{ v: boat }, { v: crates }, { v: pounds }]));
  if (total.length > 0) s.line(6, 1, total);
  return s;
}
const log = (): XSheet => catches("Log");
async function lines(now: readonly XSheet[], old: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Boats.xlsx", [...now]), "--against", bookFile("Boats, as they were.xlsx", [...old])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("typed number"));
}
const TOTAL = { v: "Total" };

it("names the typed totals of a new sheet, with the formula for the first", async () => {
  expect(await lines([log(), catches("March", TOTAL, { v: 50 }, { v: 444 })], [log()])).toEqual([
    '- sheet "March", B6 to C6: the totals are typed numbers: they stay as they are when one of the rows above is corrected. Have formulas add them up, `=SUM(B2:B5)` in B6, then run ao check on it with --values, which stores what they come to.',
  ]);
  expect(await lines([log(), catches("March", TOTAL, { v: 50 }, { f: "SUM(C2:C5)", v: 444 })], [log()])).toEqual([
    '- sheet "March", B6: the total is a typed number: it stays as it is when one of the rows above is corrected. Have a formula add them up, `=SUM(B2:B5)` in B6, then run ao check on it with --values, which stores what it comes to.',
  ]);
});

it("names a typed total that an empty row parts from the rows it adds up", async () => {
  const apart = (total: number): XSheet => {
    const s = catches("March");
    s.line(7, 1, [TOTAL, { v: total }]);
    return s;
  };
  expect(await lines([log(), apart(50)], [log()])).toEqual([
    '- sheet "March", B7: the total is a typed number: it stays as it is when one of the rows above is corrected. Have a formula add them up, `=SUM(B2:B5)` in B7, then run ao check on it with --values, which stores what it comes to.',
  ]);
  expect(await lines([log(), apart(44)], [log()])).toEqual([]);
});

it("says nothing of a sheet that stood there, of a number that is no sum of its rows, or where the workbook's own totals are typed", async () => {
  const typed = [TOTAL, { v: 50 }, { v: 444 }];
  expect(await lines([catches("Log", ...typed)], [log()])).toEqual([]);
  expect(await lines([log(), catches("March", TOTAL, { v: 61 })], [log()])).toEqual([]);
  expect(await lines([log(), catches("March", { v: "Osprey" }, { v: 50 })], [log()])).toEqual([]);
  expect(await lines([catches("Log", ...typed), catches("March", ...typed)], [catches("Log", ...typed)])).toEqual([]);
});

it("names typed totals that stand in a column beside their figures", async () => {
  const crates = (last: readonly number[], head = "In all"): XSheet => {
    const s = new XSheet("Weeks");
    s.line(1, 1, ["Boat", "May", "June", "July", head].map((v) => ({ v })));
    [["Curlew", 14, 9, 30], ["Dunlin", 9, 11, 12], ["Teal", 21, 7, 5], ["Eider", 6, 8, 1]].forEach((r, i) => s.line(i + 2, 1, [...r, last[i] ?? 0].map((v) => ({ v }))));
    return s;
  };
  expect(await lines([log(), crates([53, 32, 33, 15])], [log()])).toEqual([
    '- sheet "Weeks", E2 to E5: the totals are typed numbers: they stay as they are when one of the figures beside them is corrected. Have formulas add them up, `=SUM(B2:D2)` in E2, then run ao check on it with --values, which stores what they come to.',
  ]);
  // One row that is no sum: whatever the column says, it is not that.
  expect(await lines([log(), crates([53, 32, 33, 16])], [log()])).toEqual([]);
  expect(await lines([log(), crates([53, 32, 33, 15], "Total per boat")], [log()])).toEqual([]);
});

it("names the typed totals of a workbook that the session made, not where a person's own are typed too, and of no other that stands alone", async () => {
  const root = mkdtempSync(join(tmpdir(), "ao-typed-"));
  const at = (name: string): string => join(root, "work", name);
  const env = (session: string): NodeJS.ProcessEnv => ({ PATH: "", HOME: join(root, "home"), TMPDIR: join(root, "t"), AO_DATA: join(root, "data"), CLAUDE_CODE_SESSION_ID: session });
  const request = (session: string): void => {
    const input = JSON.stringify({ session_id: session, cwd: join(root, "work"), hook_event_name: "UserPromptSubmit", prompt: "What did they bring in?" });
    spawnSync("sh", [join(import.meta.dirname, "../../plugin/hooks/start.sh")], { input, env: { ...env(session), PATH: process.env["PATH"] ?? "" }, cwd: join(root, "work") });
  };
  const typed = bookFile("Boats.xlsx", [catches("March", TOTAL, { v: 50 }, { v: 444 })]);
  const said = async (name: string, session: string): Promise<string[]> => (await runAo(["check", at(name)], env(session))).text.split("\n").filter((l) => l.includes("typed number"));
  try {
    for (const d of ["home", "t", "work"]) mkdirSync(join(root, d));
    writeFileSync(at("Boats.txt"), "Curlew, Dunlin, Teal, Eider");
    copyFileSync(typed, at("Made.xlsx"));
    expect(await said("Made.xlsx", "one")).toEqual([]);
    rmSync(at("Made.xlsx"));
    request("one");
    copyFileSync(typed, at("Made.xlsx"));
    expect(await said("Made.xlsx", "one")).toEqual([expect.stringContaining('sheet "March", B6 to C6: the totals are typed numbers')]);
    request("two");
    copyFileSync(typed, at("April.xlsx"));
    expect(await said("April.xlsx", "two")).toEqual([]);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

it("is told already where the reply says that the figures are typed", () => {
  const key = "typed totals March";
  expect(isTold({ key }, "The sheet March holds plain numbers, no formulas.")).toBe(true);
  expect(isTold({ key }, "The sheet March adds up to 444.")).toBe(false);
});
