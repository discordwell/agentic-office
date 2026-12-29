// Colour rules and what a cell takes, by the lines of format.md: made in every form, changed, ordered, taken off and refused.
import { expect, test } from "vitest";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made } from "../testing/sheets.ts";

const DUES = made({ Dues: [["Boat", "State", "Fee", "Limit"], ["Gig", "Paid", 12, 10], ["Skiff", "late", 8, 9], ["Punt", "Paid", 30, 20], ["Raft", null, 4, 5]], Lists: [["Paid", "x"], ["late", "y"], ["lost", "z"]] }, (dues) => {
  dues.conditional.push({ sqref: "C2:C5", formula: "C2>10", dxf: "good" }, { sqref: "C2:C5", formula: "C2>25", dxf: "alert" });
  dues.validations.push({ sqref: "B2:B5", type: "list", formula1: '"Paid,late"' });
});
const [RED, GREEN, YELLOW] = ["red", "green", "yellow"].map((c) => `light ${c} fill, dark ${c} font`);
const OWN = [`conditional C2:C5: ${GREEN} when C2>10`, `conditional C2:C5: ${RED} when C2>25`, "validation B2:B5: takes one of: Paid, late"];
const rules = (r: FolderSaved): string[] => r.lines("format.md").filter((l) => /^(?:conditional|validation) /u.test(l));
const format = (to: (lines: string[]) => string[], file = DUES): Promise<FolderSaved> => folderSaved(file, { "format.md": to });
const above = (...lines: string[]) => (l: string[]): string[] => l.flatMap((x) => (x === "## Dues" ? [x, ...lines] : [x]));
const instead = (from: string, ...to: string[]) => (l: string[]): string[] => l.flatMap((x) => (x === from ? to : [x]));

test("a colour rule is made in each form a person writes it and stands over the rules whose lines are below it", async () => {
  const forms: readonly (readonly [string, string])[] = [
    ["C2:C5: red when C2<D2", `C2:C5: ${RED} when C2<D2`], ["D2:D5: green when value = 5", `D2:D5: ${GREEN} when value = 5`], ["D2:D5: yellow when value between 5 and 9", `D2:D5: ${YELLOW} when value between 5 and 9`],
    ['A2:A5: yellow when text contains "ig"', `A2:A5: ${YELLOW} when text contains "ig"`], ['A2:D5: light blue fill when $B2="late"', 'A2:D5: light blue fill when $B2="late"'], ["D2:D5: fill C6EFCE, bold when top 3", "D2:D5: light green fill, bold when top 3"],
    ["D2:D5: red when bottom 10%", `D2:D5: ${RED} when bottom 10%`], ["A2:A5: red when duplicate values", `A2:A5: ${RED} when duplicate values`], ["D2:D5: red when above average", `D2:D5: ${RED} when above average`],
    ["B2:B5: red when blank", `B2:B5: ${RED} when blank`], ["D2:D5: colour scale", "D2:D5: colour scale"], ["C2:C5: data bar", "C2:C5: data bar"],
  ];
  const r = await format(above(...forms.map(([typed]) => `conditional ${typed}`)));
  expect(r.not).toEqual([]);
  expect(rules(r)).toEqual([...forms.map(([, shown]) => `conditional ${shown}`), ...OWN]);
  const between = await format(instead(OWN[1] ?? "", "conditional C2:C5: yellow when C2>20", OWN[1] ?? ""));
  expect(rules(between)).toEqual([OWN[0], `conditional C2:C5: ${YELLOW} when C2>20`, OWN[1], OWN[2]]);
});

test("a colour rule's line changed changes its test or its cells, and taken out takes that rule alone", async () => {
  const changed = await format((l) => l.map((x) => x.replace("C2>10", "C2>11").replace(`C2:C5: ${RED}`, `C2:D9: ${RED}`)));
  expect(rules(changed)).toEqual([`conditional C2:C5: ${GREEN} when C2>11`, `conditional C2:D9: ${RED} when C2>25`, OWN[2]]);
  expect(rules(await format(instead(OWN[0] ?? "")))).toEqual(OWN.slice(1));
});

test("a cell takes a list typed or read from cells, or a number, a day, a time or a text within bounds", async () => {
  const forms: readonly (readonly [string, string, string])[] = [
    ["D2:D5", "takes one of: 5, 10, 20", "takes one of: 5, 10, 20"], ["A2:A5", "takes one of: (from Lists!A1:A3)", "takes one of: Paid, late, lost (from Lists!$A$1:$A$3)"], ["A2:A5", "list Gig, Skiff", "takes one of: Gig, Skiff"],
    ["C2:C5", "takes a whole number between 1 and 50", "takes a whole number between 1 and 50"], ["C2:C5", "takes a number at least 0.5", "takes a number at least 0.5"], ["C2:C5", "takes a date between 2027-01-01 and 2027-12-31", "takes a date between 2027-01-01 and 2027-12-31"],
    ["C2:C5", "takes a time before 17:30", "takes a time less than 17:30"], ["A2:A5", "takes text of at most 20 characters", "takes a text whose length is at most 20"],
  ];
  for (const [cells, typed, shown] of forms) expect(rules(await format(above(`validation ${cells}: ${typed}`)))).toEqual([...OWN, `validation ${cells}: ${shown}`]);
});

test("a list's line takes new choices, new cells to read and more cells, and goes with its line", async () => {
  const to = (words: string): Promise<FolderSaved> => format(instead(OWN[2] ?? "", `validation ${words}`));
  expect(rules(await to("B2:B9: takes one of: Paid, late, lost")).at(-1)).toBe("validation B2:B9: takes one of: Paid, late, lost");
  const read = await to("B2:B5: takes one of: (from Lists!A1:A2)");
  expect(rules(read).at(-1)).toBe("validation B2:B5: takes one of: Paid, late (from Lists!$A$1:$A$2)");
  const wider = await folderSaved(read.file, { "format.md": (l) => l.map((x) => x.replace("$A$1:$A$2", "$A$1:$A$3")) });
  expect(rules(wider).at(-1)).toBe("validation B2:B5: takes one of: Paid, late, lost (from Lists!$A$1:$A$3)");
  const typed = await folderSaved(read.file, { "format.md": (l) => l.map((x) => x.replace("Paid, late (", "Paid, lost (")) });
  expect([rules(typed).at(-1), typed.not.length]).toEqual([rules(read).at(-1), 1]);
  expect(rules(await format(instead(OWN[2] ?? "")))).toEqual(OWN.slice(0, 2));
});

test("a rule with a look or a test that is none, a cell given two lists, and a list read from no sheet or a block are refused", async () => {
  const bad = [
    "conditional C2:C5: sparkly when C2<5", "conditional C2:C5: red", "conditional C2:C5: red when =SUM(", "conditional C2:C5: red when C2>Nope!A1", "conditional C2:C5: red when C2>Lists!A1",
    "validation B4:B5: takes one of: x, y", "validation D2:D5: takes one of: (from Nope!A1:A3)", "validation D2:D5: takes one of: (from Lists!A1:B3)", "validation C2:C5: takes anything nice",
  ];
  for (const line of bad) {
    const r = await format(above(line));
    expect([line, rules(r), r.not.length]).toEqual([line, OWN, 1]);
  }
});
