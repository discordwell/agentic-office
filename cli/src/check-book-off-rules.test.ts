// ao check on values that the drop-down list or the input rule of their cell does not take.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const STATES = ["Dry", "Wet", "Dry", "Bogged", "Wet"];
interface Made {
  readonly states?: readonly string[];
  readonly days?: number;
  /** The choices of column B: typed ones, or the cells that hold them, on a sheet of their own. */
  readonly list?: string;
  readonly choices?: readonly XCell[];
}

/** Sheet "Paths": a path a row from row 2, with its state, which has a drop-down list, and the days it is closed, 0 to 7. */
function book({ states = STATES, days = 2, list = '"Dry,Wet,Bogged"', choices = [] }: Made = {}): string {
  const s = new XSheet("Paths");
  s.cols.push({ min: 1, max: 3, width: 16 });
  s.line(1, 1, [{ v: "Path" }, { v: "State" }, { v: "Days closed" }]);
  states.forEach((v, k) => s.line(k + 2, 1, [{ v: `Path ${String.fromCharCode(65 + k)}` }, { v }, { v: k === 0 ? days : 1 }]));
  if (list !== "") s.validations.push({ sqref: "B2:B6", type: "list", formula1: list });
  s.validations.push({ sqref: "C2:C6", type: "whole", formula1: "0", formula2: "7" });
  const own = new XSheet("States");
  choices.forEach((c, k) => own.line(k + 1, 1, [c]));
  return bookFile("Paths.xlsx", choices.length === 0 ? [s] : [s, own]);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a value that a drop-down list does not offer, and one that an input rule does not take", async () => {
  const states = ["Dry", "Flooded", "Dry", "Bogged", "wet"];
  expect(await said(book({ states, days: 9 }), book())).toEqual([
    '- sheet "Paths", C2: it holds 9, which its input rule does not take (whole number between 0 and 7). Write a value that the rule takes, or widen the rule where the request asks for it.',
    '- sheet "Paths", B3: it holds "Flooded", which its drop-down list does not offer (Dry, Wet, Bogged). Write one that it offers, or add it to the list where it belongs there.',
  ]);
  expect(await said(book({ states, days: 9 }), book({ states, days: 9 }))).toEqual([]);
});

it("names what stands in the cells that a new list is put on and that it leaves out", async () => {
  expect(await said(book({ list: '"Dry,Wet"' }), book({ list: "" }))).toEqual([
    '- sheet "Paths", B5: it holds "Bogged", which its drop-down list does not offer (Dry, Wet). Write one that it offers, or add it to the list where it belongs there.',
  ]);
});

it("leaves what was entered before a new rule as it is, and asks for another value where the change wrote it", async () => {
  const hours = (all: readonly number[], isRuled: boolean): string => {
    const s = new XSheet("Hire");
    s.line(1, 1, [{ v: "Boat" }, { v: "Hours" }]);
    all.forEach((v, k) => s.line(k + 2, 1, [{ v: ["Tern", "Alder", "Heron", "Kelpie"][k] ?? "" }, { v }]));
    if (isRuled) s.validations.push({ sqref: "B2:B40", type: "whole", formula1: "1", formula2: "8" });
    return bookFile("Hire.xlsx", [s]);
  };
  const line = (fix: string): string => `- sheet "Hire", B3: it holds 9, which its input rule does not take (whole number between 1 and 8). ${fix}, or widen the rule where the request asks for it.`;
  expect(await said(hours([6, 9, 4, 8], true), hours([6, 9, 4, 8], false))).toEqual([line("Leave what was entered before the rule and say so in your reply")]);
  expect(await said(hours([6, 9, 4, 8], true), hours([6, 7, 4, 8], true))).toEqual([line("Write a value that the rule takes")]);
});

it("tells of a rule that stayed on its cells as the rows moved, and not of the values that came under it", async () => {
  const boats = (from: number): string => {
    const s = new XSheet("Hire");
    s.line(1, 1, [{ v: "Boat" }, { v: "Hours" }]);
    [["Tern", 60], ["Alder", 45], ["Heron", 6], ["Kelpie", 4], ["Osprey", 5], ["Curlew", 70], ["Teal", 80]].slice(from).forEach(([boat = "", v = 0], k) => s.line(k + 2, 1, [{ v: boat }, { v }]));
    s.validations.push({ sqref: "B4:B6", type: "whole", formula1: "1", formula2: "8" });
    return bookFile("Hire.xlsx", [s]);
  };
  expect(await said(boats(1), boats(0))).toEqual([expect.stringContaining("rows moved and left an input rule on B4:B6, whose rows are 3 to 5 now")]);
});

it("reads the choices from their cells, and says nothing where one of them is a formula whose value the file does not hold", async () => {
  const from = (last: XCell): Made => ({ states: ["Dry", "Flooded", "Dry", "Bogged", "Wet"], list: "States!$A$1:$A$3", choices: [{ v: "Dry" }, { v: "Bogged" }, last] });
  const old = (last: XCell): string => book({ ...from(last), states: STATES });
  expect((await said(book(from({ v: "Wet" })), old({ v: "Wet" }))).join("\n")).toContain('B3: it holds "Flooded", which its drop-down list does not offer (Dry, Bogged, Wet, from States!$A$1:$A$3)');
  const unworked: XCell = { f: 'PROPER("flooded")' };
  expect((await said(book(from(unworked)), old(unworked))).filter((l) => l.includes("drop-down"))).toEqual([]);
});

it("says nothing of a list that a function works out, and reads all that a formula spills", async () => {
  // "INDIRECT(States!A1)" offers what stands under the name that A1 holds, and not that name.
  const from = (list: string, choices: readonly XCell[]): Made => ({ list, choices, states: ["Dry", "Flooded", "Dry", "Bogged", "Wet"] });
  for (const list of ["INDIRECT(States!$A$1)", "OFFSET(States!$A$1,1,0,9)"]) expect(await said(book(from(list, [{ v: "Hill_paths" }])), book({ ...from(list, [{ v: "Hill_paths" }]), states: STATES }))).toEqual([]);
  const spilled: readonly XCell[] = [{ f: "_xlfn.UNIQUE(C1:C9)", v: "Dry", store: { kind: "array", ref: "A1:A3", dynamic: true } }, { v: "Bogged", member: true }, { v: "Wet", member: true }];
  const [now, old] = [from("_xlfn.ANCHORARRAY(States!$A$1)", spilled), { ...from("_xlfn.ANCHORARRAY(States!$A$1)", spilled), states: STATES }];
  expect(await said(book(now), book(old))).toEqual([expect.stringMatching(/B3: it holds "Flooded", which its drop-down list does not offer \(Dry, Bogged, Wet, from /u)]);
});

it("names a list and a rule that refused a wrong entry before and take any since a script wrote them anew", async () => {
  const stops = (on: string): string => {
    const file = book();
    return written("Paths.xlsx", editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", (x) => x.replace(/ show(?:Input|Error)Message="\w+"/gu, "").replace(/<dataValidation /gu, `<dataValidation ${on}`)));
  };
  const LINE = '- sheet "Paths", B2 to C2: their drop-down lists and input rules take any entry now, and refused a wrong one before the change. Unless that was asked for, let them stop a wrong entry again (openpyxl: `showErrorMessage = True` on each DataValidation, which it leaves off by itself).';
  expect(await said(stops('showErrorMessage="0" '), stops('showErrorMessage="1" '))).toEqual([LINE]);
  expect(await said(stops('showErrorMessage="1" errorStyle="warning" '), stops('showErrorMessage="1" '))).toEqual([LINE]);
  expect(await said(stops(""), stops('showErrorMessage="0" '))).toEqual([]);
  // Another rule on the same cells still stops one, as Excel leaves them where lists were copied over one another.
  const both = editedPart(new Uint8Array(readFileSync(stops('showErrorMessage="1" '))), "xl/worksheets/sheet1.xml", (x) => x.replace(/(<dataValidations[^>]*>)(.*?)(?=<\/dataValidations>)/su, (_, open: string, all: string) => `${open}${all}${all.replaceAll('showErrorMessage="1"', 'showErrorMessage="0"')}`));
  expect(await said(written("Paths.xlsx", both), stops('showErrorMessage="1" '))).toEqual([]);
  expect(await said(stops('showErrorMessage="1" '), stops('showErrorMessage="1" '))).toEqual([]);
});

it("says nothing of the heading over a list that is set on the whole column", async () => {
  const whole = (states: readonly string[], head: string): string => {
    const file = editedPart(new Uint8Array(readFileSync(book({ states }))), "xl/worksheets/sheet1.xml", (x) => x.replace('sqref="B2:B6"', 'sqref="B1:B1048576"').replace(">State<", `>${head}<`));
    return written("Paths.xlsx", editedPart(file, "xl/sharedStrings.xml", (x) => x.replace(">State<", `>${head}<`)));
  };
  expect(await said(whole(STATES, "State now"), whole(STATES, "State"))).toEqual([]);
  expect(await said(whole(["Dry", "Flooded", "Dry", "Bogged", "Wet"], "State now"), whole(STATES, "State"))).toEqual([expect.stringContaining('B3: it holds "Flooded"')]);
});

it("leaves a list that lets other words in to those who used it so before", async () => {
  const free = (states: readonly string[]): string =>
    written("Paths.xlsx", editedPart(new Uint8Array(readFileSync(book({ states }))), "xl/worksheets/sheet1.xml", (x) => x.replace(/ showErrorMessage="\w+"/gu, "")));
  expect(await said(free(["Dry", "Flooded", "Shut", "Bogged", "Wet"]), free(["Dry", "Flooded", "Dry", "Bogged", "Wet"]))).toEqual([]);
  expect(await said(free(["Dry", "Flooded", "Dry", "Bogged", "Wet"]), free(STATES))).toEqual([expect.stringContaining('B3: it holds "Flooded"')]);
});
