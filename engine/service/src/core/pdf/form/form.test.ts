// A form as it is read: what each field is, holds and takes, and which of the words the page prints name it.
import { expect, test } from "vitest";
import type { FieldLabel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { pathObject, type TextRun } from "../read/testing/engine.ts";
import { formOf, type Box } from "../testing/form.ts";
import { matchLabel, shapeLabel } from "./label-text.ts";

const js = (code: string): string => `<< /S /JavaScript /JS (${code.replace(/[()]/gu, "\\$&")}) >>`;
const at = (x: number, baseline: number, text: string, size = 10): TextRun => ({ text, x, baseline, size });
const TICK = "/FT /Btn";

test("a field says what it is, what it holds, what it takes and how it looks", async () => {
  const form = await formOf({
    boxes: [
      { name: "Code", at: [150, 84, 300, 102], keys: `/FT /Tx /V (12345) /MaxLen 5 /Ff 16777218 /DA (/Helv 9 Tf 0 0 1 rg) /AA << /F ${js("AFSpecial_Format(0);")} >>` },
      { name: "Agree", at: [72, 142, 82, 152], keys: "/FT /Btn /V /Yes /AS /Yes /AP << /N << /Yes 8 0 R /Off 8 0 R >> >>" },
      { name: "Colour", keys: "/FT /Btn /Ff 49152 /V /2", buttons: [[[72, 192, 82, 202], "1"], [[72, 212, 82, 222], "2"]] },
      { name: "Reason", at: [150, 252, 300, 292], keys: "/FT /Ch /Opt [[(LI) (Low income)] [(SR) (Senior)]] /V (SR)" },
    ],
    runs: [at(90, 201, "Red"), at(90, 221, "Blue"), at(72, 188, "Favourite colour")],
    form: "/NeedAppearances true",
  });
  expect(form.model.form?.fields.map((f) => [f.fullName, f.kind, f.value, f.choices])).toEqual([
    ["Code", "text", { v: "text", text: "12345" }, []],
    ["Agree", "checkbox", { v: "state", on: true, state: "/Yes" }, [{ export: "/Yes", shown: "Yes" }]],
    ["Colour", "radio", { v: "state", on: true, state: "/2" }, [{ export: "/1", shown: "Red" }, { export: "/2", shown: "Blue" }]],
    ["Reason", "list", { v: "chosen", exports: ["SR"] }, [{ export: "LI", shown: "Low income" }, { export: "SR", shown: "Senior" }]],
  ]);
  const code = form.field("Code");
  expect(code).toMatchObject({ maxLen: 5, format: { f: "zip" }, flags: { comb: true, required: true }, widgets: [{ look: { size: 9, color: "#0000ff" } }] });
  expect(form.model.form?.needAppearances).toBe(true);
  expect(form.label("Colour")).toBe("Favourite colour");
});

test("a sum over named fields is known with its parts, any other script by the fields it names", async () => {
  const form = await formOf({
    boxes: [
      { name: "Wages", at: [150, 100, 300, 118] },
      { name: "Total", at: [150, 130, 300, 148], keys: `/FT /Tx /AA << /C ${js('AFSimple_Calculate("SUM", new Array("Wages"));')} >>` },
      { name: "Copy", at: [150, 160, 300, 178], keys: `/FT /Tx /AA << /C ${js('event.value = this.getField("Wages").value;')} >>` },
    ],
    form: "/CO [101 0 R 102 0 R]",
  });
  const wages = form.field("Wages").anchor;
  expect(form.field("Total").calc).toEqual({ kind: "simple", fn: "SUM", of: [wages] });
  expect(form.field("Copy").calc).toEqual({ kind: "script", mentions: [wages] });
  expect(form.model.form?.calcOrder).toEqual([form.field("Total").anchor, form.field("Copy").anchor]);
});

/** Where the words that name a field stand: the boxes, the page's words, and the label of each box. */
const PLACES: Readonly<Record<string, readonly [boxes: readonly Box[], runs: readonly TextRun[], labels: readonly string[]]>> = {
  "left of a box, after a tick box": [
    [{ name: "a", at: [150, 90, 300, 104] }, { name: "b", at: [72, 142, 82, 152], keys: TICK }],
    [at(72, 100, "1. Name"), at(90, 151, "I agree")],
    ["1. Name", "I agree"],
  ],
  "before dots that lead to the box": [
    [{ name: "a", at: [450, 88, 500, 102] }, { name: "b", at: [500, 142, 510, 152], keys: TICK }],
    [at(72, 100, "6 Total taxes"), at(160, 100, ". ".repeat(20).trim()), at(380, 100, "6"), at(72, 151, `If new, check here ${". ".repeat(25).trim()}`)],
    ["6 Total taxes", "If new, check here"],
  ],
  "a question over boxes of one letter each, not the box after them": [
    [{ name: "a", at: [54, 240, 64, 252], keys: TICK }, { name: "b", at: [80, 240, 90, 252], keys: TICK }, { name: "c", at: [128, 240, 183, 252] }],
    [at(54, 238, "Sex", 7), at(129, 238, "Born on (day/month/year)", 7), at(66, 249, "H", 9.5), at(92, 249, "M", 9.5)],
    ["Sex: H", "Sex: M", "Born on (day/month/year)"],
  ],
  "a question whose last line the box stands over, not the next one under it": [
    [{ name: "a", at: [72, 307, 540, 345], keys: "/FT /Tx /Ff 4096" }, { name: "b", at: [72, 363, 540, 400], keys: "/FT /Tx /Ff 4096" }],
    [at(72, 300, "7. Names of all persons who are dependent on me for support, my relationship", 9), at(72, 311, "with each person, and how much I give.", 9), at(72, 356, "8. Any debts (describe the amounts owed and to whom", 9), at(72, 367, "they are payable):", 9)],
    ["7. Names of all persons who are dependent on me for support", "8. Any debts (describe the amounts owed and to whom they are payable):"],
  ],
  "the row and the heading of a table, a row that has two boxes in one column counted once": [
    [0, 1, 2].flatMap((r): Box[] => [{ name: `s${r}`, at: [72, 110 + 24 * r, 160, 122 + 24 * r] }, { name: `e${r}`, at: [72, 122 + 24 * r, 160, 134 + 24 * r] }, { name: `c${r}`, at: [200, 110 + 24 * r, 260, 134 + 24 * r] }]),
    [at(72, 100, "(a) Dates"), at(200, 100, "(b) Code")],
    [1, 2, 3].flatMap((r) => [`row ${r} \u00b7 (a) Dates`, `row ${r} \u00b7 (a) Dates`, `row ${r} \u00b7 (b) Code`]),
  ],
  "a table's question over its Yes and No": [
    [130, 154, 178].flatMap((top, i): Box[] => [{ name: `y${i}`, at: [300, top, 309, top + 9], keys: TICK }, { name: `n${i}`, at: [340, top, 349, top + 9], keys: TICK }]),
    [at(295, 70, "(d) Was the care provider", 7), at(295, 78, "your household employee?", 7), ...[138, 162, 186].flatMap((y) => [at(312, y, "Yes", 7), at(352, y, "No", 7)])],
    [1, 2, 3].flatMap((r) => [`row ${r} \u00b7 (d) Yes`, `row ${r} \u00b7 (d) No`]),
  ],
};
test.each(Object.entries(PLACES))("a field's label is %s", async (_, [boxes, runs, labels]) => {
  expect((await formOf({ boxes, runs })).labels()).toEqual(labels);
});

test("a tag of the file names its field before the words beside it do, and a ruled box's title names the fields in it", async () => {
  const tagged = await formOf({
    boxes: [{ name: "Name", at: [150, 90, 300, 104] }, { name: "Signed", at: [150, 170, 300, 184] }, { name: "Phone", at: [150, 222, 300, 236] }, { name: "Email", at: [150, 244, 300, 258] }],
    catalog: "/StructTreeRoot 50 0 R",
    more: [
      { num: 50, body: "<< /Type /StructTreeRoot /K [51 0 R 52 0 R] >>" },
      { num: 51, body: "<< /S /Form /Alt (Full name) /Pg 3 0 R /K << /Type /OBJR /Obj 100 0 R >> >>" },
      { num: 52, body: "<< /S /Form /Alt (Date signed) /Pg 3 0 R /K << /Type /OBJR /Obj 101 0 R >> >>" },
    ],
    runs: [at(80, 101, "Here"), at(80, 212, "Contact details"), at(80, 233, "Phone"), at(80, 255, "Email")],
    objects: [pathObject(0, { x0: 70, top: 200, x1: 320, bottom: 265 }, null, "#000000")],
  });
  expect(tagged.labels()).toEqual(["Full name", "Date signed", "Phone", "Email"]);
  expect(tagged.model.form?.sections.map((s) => [s.title, s.fields.length])).toEqual([["Contact details", 2]]);
});

test("a label is sure where the field's tooltip says the same item, and not where it says another or the word stands alone", async () => {
  const form = await formOf({
    boxes: [
      { name: "Family", at: [300, 100, 450, 112], keys: "/FT /Tx /TU (Part 2. Your Full Legal Name. 1. A. Enter Family Name.)" },
      { name: "Other", at: [300, 160, 450, 172], keys: "/FT /Tx /TU (Part 2. Other Names Used. 3. A. Enter Family Name.)" },
      { name: "Alone", at: [72, 210, 82, 220], keys: TICK },
    ],
    runs: [at(72, 110, "1.a. Family Name"), at(72, 170, "2.a. Family Name"), at(86, 218, "No")],
  });
  expect(form.model.form?.fields.map((f) => [f.label.text, f.label.sure])).toEqual([["1.a. Family Name", true], ["2.a. Family Name", false], ["No", false]]);
});

test("a long label is cut to what is entered, and an aside that never closes does not hold it up", () => {
  for (const [printed, label] of [
    ["6 Total taxes before adjustments  6", "6 Total taxes before adjustments"],
    ["1 Name of entity/individual. An entry is required. (For a sole proprietor or disregarded entity, enter the owner's name on line 1.)", "1 Name of entity/individual."],
    ["9 Add lines 1z, 2b, 3b, 4b, 5b, 6b, 7a, and 8. This is your total income 9", "9 Add lines 1z, 2b, 3b, 4b, 5b, 6b, 7a, and 8. This is your total income"],
    [`1. ${"Provide ".repeat(30).trim()} (${"see ".repeat(80).trim()}`, `1. ${"Provide ".repeat(30).trim()}`],
  ] as const)
    expect(shapeLabel(printed)).toBe(label);
});

test("a field is found by the words of its label, with its section's, and by its tooltip only where no label has them", () => {
  const field = (anchor: string, text: string, section: string | null, tooltip: string | null) => ({ anchor: anchor as AnchorId, label: { text, source: "left", sure: true, alsoTooltip: null, hint: null } as FieldLabel, section, tooltip });
  const fields = [field("a", "7a. Wages", "Part 2. Income", null), field("b", "7c. Total (add lines 7a and 7b)", "Part 2. Income", null), field("c", "Line 3", null, "Spouse\u2019s first name")];
  expect([matchLabel("Part 2 \u00b7 Wages", fields), matchLabel("7A", fields), matchLabel("spouse's first name", fields), matchLabel("", fields)]).toEqual([["a"], ["a", "b"], ["c"], []]);
});
