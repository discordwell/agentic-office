// ao check on the fields of a Word form, its content controls, that show one answer and store another, as a script leaves
// them that writes their words alone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const control = (id: number, kind: string, shows: string): string => `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${kind}</w:sdtPr><w:sdtContent>${run(shows)}</w:sdtContent></w:sdt>`;
const box = (id: number, sign: string, ticked: boolean): string =>
  control(id, `<w14:checkbox ${W14}><w14:checked w14:val="${ticked ? 1 : 0}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>`, sign);
const item = (name: string): string => `<w:listItem w:displayText="${name}" w:value="${name.toLowerCase()}"/>`;
const choice = (id: number, shows: string, kind = "w:dropDownList"): string => control(id, `<${kind}>${["Quay", "Pontoon"].map(item).join("")}</${kind}>`, shows);
const day = (id: number, shows: string, stored: string): string =>
  control(id, `<w:date w:fullDate="${stored}T00:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/></w:date>`, shows);
const line = (label: string, field: string): string => `<w:p>${run(`${label}: `)}${field}</w:p>`;

interface Made {
  readonly fuel?: readonly [sign: string, ticked: boolean];
  readonly power?: readonly [sign: string, ticked: boolean];
  readonly mooring?: string;
  readonly kind?: string;
  readonly arrives?: readonly [shows: string, stored: string];
}
const form = ({ fuel = ["☒", true], power = ["☐", false], mooring = "Quay", kind, arrives = ["4 March 2026", "2026-03-04"] }: Made = {}): string =>
  wordFile(
    "Berth.docx",
    `${para("Request for a berth")}${line("Mooring", choice(11, mooring, kind))}${line("Arrives on", day(12, ...arrives))}<w:p>${box(13, ...fuel)}${run(" Fuel ")}${box(14, ...power)}${run(" Shore power")}</w:p>`,
  );

it("names tick boxes whose sign says otherwise than their state, by the words after each", async () => {
  expect(await findings(form({ fuel: ["☐", true], power: ["☒", false] }), form())).toEqual([
    '- 2 tick boxes: they show one thing and store another: the one by "Fuel" shows ☐ and is stored as ticked and the one by "Shore power" shows ☒ and is stored as not ticked, so a program that reads the form gets the other answer. Set w14:val of the w14:checked in each w14:checkbox to what the sign shows, 1 for ticked and 0 for empty.',
  ]);
  const one = '- the tick box by "Shore power": it shows ☑ and is stored as not ticked, so a program that reads the form gets the other answer. Set w14:val of the w14:checked in its w14:checkbox to what the sign shows, 1 for ticked and 0 for empty.';
  expect(await findings(form({ power: ["☑", false] }), form())).toEqual([one]);
  expect(await findings(form({ power: ["☑", false] }))).toEqual([one]);
  expect(await findings(form({ fuel: ["☐", false], power: ["☒", true] }), form())).toEqual([]);
});

it("names a choice that the field's list does not offer, but not in a field that takes any words", async () => {
  expect(await findings(form({ mooring: "Buoy" }), form())).toEqual([
    '- the form: the choice by "Mooring" says "Buoy", which its list does not offer (Quay, Pontoon). Write one that it offers, or add a w:listItem for it where it belongs there.',
  ]);
  expect(await findings(form({ mooring: "Pontoon" }), form())).toEqual([]);
  expect(await findings(form({ mooring: "Buoy", kind: "w:comboBox" }), form({ kind: "w:comboBox" }))).toEqual([]);
});

it("names a date field that stores another day than it shows, and none that did so before", async () => {
  const off = { arrives: ["11 March 2026", "2026-03-04"] } as const;
  expect(await findings(form(off), form())).toEqual([
    '- the form: the date by "Arrives on" shows "11 March 2026" and stores 2026-03-04, which a program that reads the form gets. Set w:fullDate of its w:date to the day shown.',
  ]);
  expect(await findings(form({ arrives: ["11 March 2026", "2026-03-11"] }), form())).toEqual([]);
  expect(await findings(form({ ...off, mooring: "Pontoon" }), form(off))).toEqual([]);
});

const ENTER = "Click or tap here to enter text.";
/** A form of three text fields, each showing its prompt or an answer, and marked as showing its prompt or not. */
const text = (fields: readonly (readonly [shows: string, isPrompt: boolean])[]): string =>
  wordFile("Berth.docx", para("Request for a berth") + fields.map(([shows, isPrompt], k) => line(["Boat", "Owner", "Phone"][k] ?? "", control(21 + k, `${isPrompt ? "<w:showingPlcHdr/>" : ""}<w:text/>`, shows))).join(""));
const open = (): string => text([[ENTER, true], [ENTER, true], [ENTER, true]]);

it("names answers that still count as their fields' prompts, and the field left open beside them", async () => {
  expect(await findings(text([["Tern", true], ["Marta Lind", false], ["555 0101", false]]), open())).toEqual([
    `- the form: "Tern" by "Boat" still counts as its field's own prompt, so Word takes the field for one that nobody has filled in. Take <w:showingPlcHdr/> out of its w:sdtPr, and the prompt's grey off the answer.`,
  ]);
  expect(await findings(text([["Tern", true], ["Marta Lind", true], [ENTER, true]]), open())).toEqual([
    `- the form: "Tern" by "Boat" and "Marta Lind" by "Owner" still count as their fields' own prompts, so Word takes the fields for ones that nobody has filled in. Take <w:showingPlcHdr/> out of each w:sdtPr, and the prompt's grey off the answers.`,
    `- the form: a field still prints the form's own prompt "${ENTER}" ("Phone:"), where 2 others were filled in. Fill it in, or name in your reply what is still open.`,
  ]);
  expect(await findings(text([["Tern", false], ["Marta Lind", false], ["555 0101", false]]), open())).toEqual([]);
});
