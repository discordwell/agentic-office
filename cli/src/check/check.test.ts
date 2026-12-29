// ao check as it is called: what it prints and its exit, 0 with nothing to say, 1 with something wrong, 2 for a call it
// does not take.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { book, type Rows } from "@agentic-office/calls/testing/books";
import { runAo } from "../cli.ts";
import { removeCopies, written } from "../testing/files.ts";

afterEach(removeCopies);

const FEES: Rows = [["Boat", "Hours", "Fee"], ["Heron", 3, 45], ["Teal", 2, 30]];
/** The list with its total, its value stored or not. */
const total = (v?: number): Rows => [...FEES, ["Total", null, { f: "SUM(C2:C3)", ...(v === undefined ? {} : { v }) }]];
const file = (name: string, rows: Rows): string => written(name, book({ Fees: rows }));
const check = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(["check", ...args], { PATH: "" });
const NONE = "the workbook, Fees!C4: the workbook's one formula holds no stored value: a preview, a phone or a program that does not calculate shows it empty, until Excel has saved the file. Run ao check on it with --values, which works them out and stores them.";

test("a file with nothing wrong prints nothing, and one with something wrong a line for it and exit 1", async () => {
  expect(await check(file("Fees.xlsx", total(75)))).toEqual({ exit: 0, text: "" });
  expect(await check(file("Fees.xlsx", total()))).toEqual({ exit: 1, text: NONE });
});

test("--against leaves out what the file had before, and of several files takes the one that leaves the least", async () => {
  const [now, before, other] = [file("Fees.xlsx", total()), file("Before.xlsx", total()), file("Other.xlsx", total(75))];
  expect(await check(now, "--against", before)).toEqual({ exit: 0, text: "" });
  expect(await check(now, "--against", other)).toEqual({ exit: 1, text: NONE });
  expect(await check(now, "--against", other, "--against", before)).toEqual({ exit: 0, text: "" });
});

test("--values stores what the formulas come to, and says what is still wrong after it", async () => {
  const path = file("Fees.xlsx", total());
  expect(await check(path, "--values")).toEqual({ exit: 0, text: 'Stored the value of 1 formula: 1 had none: Fees!C4 "" → 75 ("Total").' });
  expect(await check(path)).toEqual({ exit: 0, text: "" });
});

test("a file that does not open is told, with why", async () => {
  const path = file("Fees.xlsx", FEES);
  writeFileSync(path, readFileSync(path).subarray(0, 900));
  expect(await check(path)).toEqual({ exit: 1, text: "Fees.xlsx is cut short, as a download that stopped leaves a file: its end is missing, and with it the list of what it holds. Ask for it again, or for another copy." });
});

test("a call it does not take, and a file that is not there, end with exit 2", async () => {
  const path = file("Fees.xlsx", FEES);
  const [missing, list] = [path.replace("Fees", "Fines"), written("Fees.csv", new Uint8Array([49]))];
  expect(await check(missing)).toEqual({ exit: 2, text: `ao: no file ${missing}` });
  expect(await check(path, "--against", missing)).toEqual({ exit: 2, text: `ao: no file ${missing}` });
  expect(await check(list)).toEqual({ exit: 2, text: `ao check looks at Word files, workbooks and decks, and ${list} is none.` });
  expect((await check()).exit).toBe(2);
});
