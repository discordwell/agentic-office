// A workbook through ao's commands: open, save, look, undo, close, new and check, each with its exit, and what it wrote opens again.
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { made, rows, withPart, type Rows } from "../../../calls/src/testing/sheets.ts";
import { runAo } from "../cli.ts";
import { removeCanned } from "../testing/canned-soffice.ts";
import { removeCopies, written } from "../testing/files.ts";
import { drawing } from "../testing/toc.ts";

afterEach(removeCopies);
afterEach(removeCanned);
const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, NO_RENDERER);
const bookIn = (path: string): WorkbookModel => {
  const m = modelOf(new Uint8Array(readFileSync(path)));
  if (typeof m === "string") throw new Error(m);
  return m.model;
};
const cell = (path: string, at: readonly [number, number], sheet = 0): unknown => {
  const c = bookIn(path).sheets[sheet]?.cells.get(...at);
  return c?.cached === undefined || c.cached === null ? null : "n" in c.cached ? c.cached.n : "s" in c.cached ? c.cached.s : c.cached;
};
const inFolder = (path: string, name: string): string => join(`${path}.ao`, name);
const typed = (path: string, name: string, to: (text: string) => string): void => writeFileSync(inFolder(path, name), to(readFileSync(inFolder(path, name), "utf8")));
const LOG: Rows = [["Boat", "Hours"], ["Gig", 2], ["Punt", 3], ["All", { f: "SUM(B2:B3)", v: 5 }]];
const log = (): string => written("Log.xlsx", made({ Log: LOG }));

test("open lays the folder out, a save writes its lines and closes it when asked, and an undo puts the file back byte for byte", async () => {
  const path = log(), was = readFileSync(path);
  expect([(await ao("open", path)).exit, existsSync(inFolder(path, "sheets/Log.md"))]).toEqual([0, true]);
  expect((await ao("save", path)).text).toMatch(/^Nothing to save/u);
  typed(path, "sheets/Log.md", (t) => t.replace("B2: 2", "B2: 4").replace("| Gig | 2", "| Gig | 4"));
  expect([(await ao("save", path, "--close")).exit, existsSync(`${path}.ao`), cell(path, [4, 2])]).toEqual([0, false, 7]);
  expect([(await ao("undo", path)).exit, readFileSync(path).equals(was)]).toEqual([0, true]);
});

test("a close names the faults its saves left, and none that the file came with or a later save mended", async () => {
  const path = written("Log.xlsx", made({ Log: [...LOG, ["Rate", { f: "B2/D9", v: { error: "#DIV/0!" } }]] }));
  await ao("open", path);
  typed(path, "sheets/Log.md", (t) => `${t}D2: =B2/E2\nD3: =B3/E3\nG2: Hours of the gig in May\nH2: 7\n`);
  await ao("save", path);
  typed(path, "sheets/Log.md", (t) => `${t}E2: 2\n`);
  await ao("save", path);
  const left = (await ao("close", path)).text.split("\n").filter((l) => l.startsWith("- "));
  expect(left).toEqual([expect.stringMatching(/"Log", D3: .*#DIV\/0!/u), expect.stringMatching(/"Log", G2: .*cut off/u)]);
});

test("an undo with the folder open puts the file back and lays the folder out from it, once for each save", async () => {
  const path = log(), was = readFileSync(path);
  await ao("open", path);
  typed(path, "sheets/Log.md", (t) => `${t}C2: 7\n`);
  await ao("save", path);
  expect(cell(path, [2, 3])).toBe(7);
  expect([(await ao("undo", path)).exit, readFileSync(path).equals(was), readFileSync(inFolder(path, "sheets/Log.md"), "utf8").includes("7")]).toEqual([0, true, false]);
  expect([(await ao("undo", path)).exit, readFileSync(path).equals(was)]).toEqual([0, true]);
});

test("a save that leaves a line unwritten ends with 1 and keeps the folder open, and a close that would drop one says so", async () => {
  const path = log();
  await ao("open", path);
  typed(path, "sheets/Log.md", (t) => `${t}C2: =NOPE(1)\nC3: 7\n`);
  expect([(await ao("save", path, "--close")).exit, existsSync(`${path}.ao`), cell(path, [3, 3])]).toEqual([1, true, 7]);
  expect([(await ao("close", path)).exit, existsSync(`${path}.ao`)]).toEqual([1, true]);
  expect([(await ao("close", path, "--discard")).exit, existsSync(`${path}.ao`)]).toEqual([0, false]);
});

test("a call on no file, on one never opened, on another's folder or on a damaged workbook ends with 2 and writes nothing", async () => {
  const path = log(), gone = join(dirname(path), "None.xlsx"), bad = written("Bad.xlsx", readFileSync(path).subarray(0, 900));
  for (const args of [["open", gone], ["save", gone], ["look", gone], ["save", path], ["open", bad], ["look", bad]]) expect([args[0], (await ao(...args)).exit]).toEqual([args[0], 2]);
  mkdirSync(`${path}.ao`);
  writeFileSync(join(`${path}.ao`, "mine.txt"), "x");
  expect([(await ao("open", path)).exit, readFileSync(join(`${path}.ao`, "mine.txt"), "utf8")]).toEqual([2, "x"]);
});

test("open again keeps lines no save took while the file stands, and lays a file changed elsewhere out anew with its stale results worked out", async () => {
  const path = log();
  await ao("open", path);
  typed(path, "sheets/Log.md", (t) => `${t}C2: kept\n`);
  await ao("open", path);
  expect(readFileSync(inFolder(path, "sheets/Log.md"), "utf8")).toContain("C2: kept");
  expect([(await ao("open", path, "--fresh")).exit, readFileSync(inFolder(path, "sheets/Log.md"), "utf8").includes("C2: kept")]).toEqual([0, false]);
  // Another program changes an hour and leaves the sum as it was.
  writeFileSync(path, withPart(new Uint8Array(readFileSync(path)), "/xl/worksheets/sheet1.xml", (x) => x.replace('r="B2"><v>2</v>', 'r="B2"><v>20</v>')));
  const r = await ao("open", path);
  expect([r.exit, r.text.includes("Log!B4 5 → 23"), cell(path, [4, 2])]).toEqual([0, true, 23]);
});

test("a save of a file that changed since it was opened writes over nothing", async () => {
  const path = log();
  await ao("open", path);
  const other = made({ Log: [["Other"]] });
  writeFileSync(path, other);
  typed(path, "sheets/Log.md", (t) => `${t}C2: mine\n`);
  await ao("save", path);
  expect([cell(path, [1, 1]), bookIn(path).sheets[0]?.cells.get(2, 1)]).toEqual(["Other", undefined]);
});

test("a look says how each sheet prints, refuses what it cannot show, and takes a sheet, a range and pages", async () => {
  const path = written("Log.xlsx", made({ Log: [...LOG, ["Half", { f: "B4/2" }]], Rates: [[1]] }));
  const look = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(["look", path, ...args], drawing([["1"], ["2"]]));
  const whole = await look();
  expect([whole.exit, /sheet "Log" .*1 page/u.test(whole.text), /sheet "Rates" .*1 page/u.test(whole.text), /"Log": 1 formula cell .*B5/u.test(whole.text)]).toEqual([0, true, true, true]);
  const one = await look("--sheet", "Rates");
  expect([one.exit, one.text.includes('sheet "Log"')]).toEqual([0, false]);
  expect((await look("--range", "Log!A1:B2", "--pages", "1")).exit).toBe(0);
  for (const bad of [["--sheet", "None"], ["--range", "A1"], ["--range", "?"], ["--pages", "0"], ["--pages", "3-1"], ["--zoom", "none"]]) expect([bad.join(" "), (await look(...bad)).exit]).toEqual([bad.join(" "), 2]);
});

test("a look of a long workbook draws the sheets its saves changed, and from the first page where they changed none", async () => {
  const path = written("Log.xlsx", made({ Log: rows(1, 1500, (r) => [`Boat ${r}`, r]), Notes: [["Rigged in May"]] }));
  await ao("open", path);
  // The renderer keeps the workbook it is given.
  const { SOFFICE = "", ...env } = drawing([["1"]]), given = join(dirname(SOFFICE), "given.xlsx"), keeper = join(dirname(SOFFICE), "keeper");
  writeFileSync(keeper, `#!/bin/sh\nfor a in "$@"; do last="$a"; done\ncp "$last" "${given}"\nexec "${SOFFICE}" "$@"\n`, { mode: 0o755 });
  const drawn = async (): Promise<string[]> => {
    expect((await runAo(["look", path], { ...env, SOFFICE: keeper })).exit).toBe(0);
    return bookIn(given).sheets.flatMap((s) => (s.state === "visible" ? [s.name] : []));
  };
  expect(await drawn()).toEqual(["Log", "Notes"]);
  typed(path, "sheets/Notes.md", (t) => t.replace("in May", "in June"));
  expect([(await ao("save", path)).exit, await drawn()]).toEqual([0, ["Notes"]]);
});

test("a look says which printed pages hold nothing, and what to write so they go", async () => {
  const path = written("Log.xlsx", made({ Log: [["Boat"], ...rows(2, 9, (r) => [`Boat ${r}`]), ...rows(10, 200, (): Rows[number] => [{ s: { fill: "DDEEFF" } }])] }));
  const r = await runAo(["look", path], drawing([["1"], ["2"]]));
  expect([/sheet "Log" prints \d+ pages.*hold no value/u.test(r.text), /`delete rows \d+ to 200`/u.test(r.text), r.text.includes("` · prints only A1:A")]).toEqual([true, true, true]);
});

test("a new workbook is made empty, from a list, and beside a file that stands is refused", async () => {
  const path = join(dirname(log()), "Plan.xlsx");
  expect([(await ao("new", path)).exit, bookIn(path).sheets.map((s) => s.name)]).toEqual([0, ["Sheet1"]]);
  typed(path, "sheets/Sheet1.md", () => "A1: Cost\nB1: 1,200\nB2: =B1*2\n");
  expect([(await ao("save", path)).exit, cell(path, [2, 2])]).toEqual([0, 2400]);
  expect([(await ao("new", path)).exit, cell(path, [2, 2])]).toEqual([2, 2400]);
  const list = written("stock.csv", new TextEncoder().encode('Code,Sent,Qty,Share\n0073,2026-05-04,"1,250",12.5%\n1204,2026-05-13,3,7%\n'));
  const from = join(dirname(list), "Stock.xlsx");
  expect((await ao("new", from, "--from", list)).exit).toBe(0);
  expect([1, 2, 3, 4].map((c) => cell(from, [2, c]))).toEqual(["0073", 46146, 1250, 0.125]);
  expect(existsSync(`${from}.ao`)).toBe(true);
  const back = join(dirname(list), "back.csv");
  expect([(await ao("new", back, "--from", from)).exit, readFileSync(back, "utf8")]).toEqual([0, "\uFEFFCode,Sent,Qty,Share\r\n0073,2026-05-04,1250,0.125\r\n1204,2026-05-13,3,0.07\r\n"]);
  expect([(await ao("new", back, "--from", from)).exit, (await ao("new", join(dirname(list), "two.csv"), "--from", `${from} · sheet Nope`)).exit]).toEqual([2, 2]);
});

test("check ends with 0 where nothing is wrong and 1 with a line for what is, and --values stores what formulas come to", async () => {
  const none = written("None.xlsx", made({ Log: [...LOG.slice(0, 3), ["All", { f: "SUM(B2:B3)" }]] }));
  expect([await ao("check", log()), (await ao("check", none)).exit, (await ao("check", none)).text.includes("Log!B4")]).toEqual([{ exit: 0, text: "" }, 1, true]);
  expect([(await ao("check", none, "--values")).exit, cell(none, [4, 2]), (await ao("check", none)).exit]).toEqual([0, 5, 0]);
  const before = written("Before.xlsx", made({ Log: [...LOG.slice(0, 3), ["All", { f: "SUM(B2:B3)" }]] }));
  const now = written("Now.xlsx", new Uint8Array(readFileSync(before)));
  expect([(await ao("check", now)).exit, (await ao("check", now, "--against", before)).exit, (await ao("check", join(dirname(now), "Not.xlsx"))).exit]).toEqual([1, 0, 2]);
  rmSync(now);
});
