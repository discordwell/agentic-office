// The fields of a form read on their lines and given a value of their kind, wherever they stand: among words, round a
// paragraph, a cell or several paragraphs, in a head, a note and a text box, content controls and older fields alike.
import { expect, test } from "vitest";
import type { Edit, Field } from "./index.ts";
import { changed, decided, linesOf, refused, texts } from "./testing/calls.ts";
import { choices, control, dated, noteMark, older, para, partOf, run, textBox, tick, word } from "./testing/word.ts";

const fieldsIn = async (file: Uint8Array): Promise<Field[]> => (await linesOf(file)).flatMap((l) => l.fields);
const valuesIn = async (file: Uint8Array): Promise<Record<string, unknown>> =>
  Object.fromEntries((await fieldsIn(file)).map((f) => [f.name, f.hint ?? f.value]));
/** The file with these fields filled, each by its name. */
async function filled(file: Uint8Array, values: Readonly<Record<string, string | number | boolean>>, tracked = false) {
  const all = await fieldsIn(file);
  const edits = Object.entries(values).map(([name, value]): Edit => ({ field: all.find((f) => f.name === name)?.id ?? name, value }));
  return changed(file, edits, { tracked });
}

const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const lease = word(
  para(run("Tenant: ") + control(11, run("Click here to enter text."), { title: "Tenant", tag: "tenant", hint: true })) +
    control(12, para(run("Bo Lind")), { title: "Agent" }) +
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(para(run("Berth")))}${control(13, cell(para(run("North"))), { title: "Berth", kind: choices("North", "South") })}</w:tr></w:tbl>` +
    para(run("From ") + control(14, run("a date"), { title: "Start", kind: dated("d MMMM yyyy"), hint: true }) + run(" on.")) +
    para(control(15, run("☐"), { title: "Power", kind: tick(false) }) + run(" Shore power")) +
    control(16, para(run("Keep it dry.")) + para(run("Keep it locked.")), { title: "Rules", kind: "<w:richText/>" }) +
    para(textBox(para(run("Code ") + control(17, run("none"), { title: "Code" })))) +
    para(run("See the note.") + noteMark(2)) +
    para(run("Rent ") + older("Rent", "FORMTEXT", '<w:textInput><w:type w:val="number"/><w:format w:val="#.##0,00"/></w:textInput>', "") + run(" a month, paid ") + older("Paid", "FORMDROPDOWN", '<w:ddList><w:listEntry w:val="monthly"/><w:listEntry w:val="yearly"/></w:ddList>', "") + run(", ") + older("Dog", "FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"0\"/></w:checkBox>", "") + run(" with a dog.")),
  { header: para(control(18, run("Draft"), { title: "State" }) + run(" of the lease")), footnotes: { 2: "Signed by nobody." } },
);
const VALUES = { Tenant: "Tove & Berg", Agent: "Ann Teal", Berth: "South", Start: "3 May 2027", Power: true, Rules: "Keep it clean.\nKeep it dry.", Code: "4711", Rent: "1.234,50", Paid: "yearly", Dog: true, State: "Final" };

test("a line has its fields: what each is called, its kind, what it takes, what it holds and its hint", async () => {
  const all = await fieldsIn(lease);
  expect(all.find((f) => f.name === "Tenant")).toEqual({
    id: "fld:11", name: "Tenant", tag: "tenant", kind: "words", value: "", hint: "Click here to enter text.", open: true,
  });
  expect(all.find((f) => f.name === "Berth")).toMatchObject({ kind: "choice", choices: ["North", "South"], value: "North" });
  expect(all.find((f) => f.name === "Start")).toMatchObject({ kind: "date", pattern: "d MMMM yyyy", value: "", hint: "a date" });
  expect(all.find((f) => f.name === "Power")).toMatchObject({ kind: "tick", value: false });
  expect(all.find((f) => f.name === "Rules")).toMatchObject({ kind: "words", value: "Keep it dry.\nKeep it locked." });
  expect(all.find((f) => f.name === "Rent")).toMatchObject({ id: "fld:Rent", tag: "Rent", kind: "number", pattern: "#.##0,00", value: "" });
  expect(all.map((f) => f.name).sort()).toEqual(Object.keys(VALUES).sort());
});

test("every field takes a value of its kind in one call, and each change names its edit", async () => {
  for (const tracked of [false, true]) {
    const r = await filled(lease, { ...VALUES, Start: "2027-05-03", Rent: 1234.5 }, tracked);
    expect(await valuesIn(r.file)).toEqual(VALUES);
    // Word keeps no revision of a tick or of an older list's choice.
    expect(r.notes.map((n) => n.code)).toEqual(tracked ? ["not_tracked", "not_tracked", "not_tracked"] : []);
    expect(r.changes.every((c) => c.edit !== undefined)).toBe(true);
    // The three older fields share a line, which is one change.
    expect(r.changes).toHaveLength(Object.keys(VALUES).length - 2);
    // Both forms of the text box say the same.
    expect(partOf(r.file).match(/4711/gu)).toHaveLength(2);
    expect(partOf(r.file)).toContain('w:fullDate="2027-05-03T00:00:00Z"');
  }
});

test("a tracked value is given back by its rejection, and one written twice reads as the last", async () => {
  const once = await filled(lease, { Tenant: "Tove Berg", Agent: "Ann Teal", Code: "4711" }, true);
  const [was, now] = [await texts(lease), await texts(await decided(once.file, "reject"))];
  expect(now).toEqual(was);
  expect(await valuesIn((await filled(once.file, { Tenant: "Tove Lind" }, true)).file)).toMatchObject({ Tenant: "Tove Lind", Agent: "Ann Teal" });
});

test("an emptied field stays a field", async () => {
  const { file } = await filled(await filled(lease, { Tenant: "Tove Berg" }).then((r) => r.file), { Tenant: "", Agent: "", Rent: "" });
  expect(await valuesIn(file)).toMatchObject({ Tenant: "", Agent: "", Rent: "" });
  expect(await valuesIn((await filled(file, { Tenant: "Bo", Agent: "Li" })).file)).toMatchObject({ Tenant: "Bo", Agent: "Li" });
});

test("a value a field does not take is refused with what it takes", async () => {
  const locked = word(para(control(21, run("4.2"), { title: "Version", props: '<w:lock w:val="contentLocked"/>' }) + older("Short", "FORMTEXT", '<w:textInput><w:maxLength w:val="3"/></w:textInput>', "")));
  const saidOf = async (file: Uint8Array, field: string, value: string | number | boolean) => (await refused(file, [{ field, value }])).refused.map((r) => [r.code, r.said]);
  expect(await saidOf(lease, "fld:13", "East")).toEqual([["choice_unknown", 'The field "Berth" (fld:13) has no choice "East": it takes "North", "South".']]);
  expect(await saidOf(lease, "fld:14", "soon")).toEqual([["date_unread", 'The field "Start" (fld:14) reads no date in "soon": give it as "2027-03-02", or as the field writes one, d MMMM yyyy.']]);
  expect((await saidOf(lease, "fld:15", "yes"))[0]?.[0]).toBe("value_unread");
  expect((await saidOf(lease, "fld:Rent", "a lot"))[0]?.[0]).toBe("number_unread");
  expect((await saidOf(locked, "fld:21", "5"))[0]?.[0]).toBe("field_shut");
  expect((await saidOf(locked, "fld:Short", "long"))[0]?.[0]).toBe("too_long");
  expect((await saidOf(lease, "fld:99", "x"))[0]?.[0]).toBe("field_unknown");
  expect((await fieldsIn(locked))[0]?.open).toBe(false);
});

test("two fields of one id, as a copied control leaves them, are two fields", async () => {
  const file = word(para(control(5, run("a"), { title: "One" }) + run(" and ") + control(5, run("b"), { title: "Two" })));
  expect((await fieldsIn(file)).map((f) => f.id)).toEqual(["fld:5", "fld:5~2"]);
  expect(await texts((await changed(file, [{ field: "fld:5~2", value: "c" }])).file)).toEqual(['⟦control "a"⟧ and ⟦control "c"⟧']);
});

const typed = (kind: string, format: string): string => `<w:textInput><w:type w:val="${kind}"/><w:format w:val="${format}"/></w:textInput>`;
const one = async (file: Uint8Array, value: string | number | boolean, tracked = false) => {
  const [f] = await fieldsIn(file);
  const r = await changed(file, [{ field: f?.id ?? "", value }], { tracked });
  return { ...r, field: (await fieldsIn(r.file))[0] };
};

test("a value goes into the field it names though the same call takes out one of its name before it", async () => {
  const file = word(["a", "b", "c"].map((x) => para(older("", "FORMTEXT", "<w:textInput/>", x))).join(""));
  const [first, second] = await linesOf(file);
  const r = await changed(file, [{ remove: first?.line ?? "" }, { field: second?.fields[0]?.id ?? "", value: "B" }]);
  expect((await fieldsIn(r.file)).map((f) => f.value)).toEqual(["B", "c"]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["removed", 0], ["text", 1]]);
});

test("a number is read in the field's own marks or as a program writes one, and nothing else is", async () => {
  const of = (format: string): Uint8Array => word(para(older("N", "FORMTEXT", typed("number", format), "")));
  for (const [format, value, shown] of [
    ["#.##0,00 €", "1.234,5", "1.234,50 €"],
    ["Fr. #'##0.00", "Fr. 5.50", "Fr. 5.50"],
    ["Rs. #,##0.00", "1,234.50", "Rs. 1,234.50"],
    ["#.##0,00", "0.125", "0,13"],
    ["#,##0.00;(#,##0.00)", -12, "(12.00)"],
    ["0.00", 1.005, "1.01"],
  ] as const)
    expect((await one(of(format), value)).field?.value).toBe(shown);
  for (const [format, value] of [["#,##0.00", "12,50"], ["0", "555-1234"], ["0", "12 apples"], ["#,##0.00", 1e21]] as const)
    expect((await refused(of(format), [{ field: "fld:N", value }])).refused.map((r) => r.code)).toEqual(["number_unread"]);
});

test("a date stores the day it was given, however little of it the pattern shows", async () => {
  for (const [format, lid, day, shown] of [
    ["d 'de' MMMM 'de' yyyy", "es-ES", "2027-05-03", "3 de mayo de 2027"],
    ["yyyy年M月d日", "zh-CN", "2027-05-03", "2027年5月3日"],
    ["dd/MM/yy", "en-GB", "1985-05-03", "03/05/85"],
    ["MMMM yyyy", "en-GB", "2027-05-03", "May 2027"],
    ["DD.MM.YYYY", "de-DE", "2027-05-03", "03.05.2027"],
  ] as const) {
    const r = await one(word(para(control(1, run("1 May 2020"), { kind: dated(format, lid, "2020-05-01T00:00:00Z") }))), day);
    expect(r.field).toMatchObject({ value: shown, day });
    expect(partOf(r.file)).toContain(`w:fullDate="${day}T00:00:00Z"`);
  }
  const german = para(older("X", "FORMTEXT", typed("date", "d. MMMM yyyy"), "1. Mai 2020")).replace("<w:t xml", '<w:rPr><w:lang w:val="de-DE"/></w:rPr><w:t xml');
  expect((await one(word(german), "2027-03-03")).field?.value).toBe("3. März 2027");
});

test("a value keeps the look of the words before it, or the look its maker gave the field", async () => {
  const bold = '<w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>old</w:t></w:r>';
  const LOOK = /<w:rPr><w:b\/><w:color w:val="C00000"\/><\/w:rPr><w:t xml:space="preserve">(?:new|two)<\/w:t>/gu;
  const filledTwice = await one((await one(word(para(control(1, bold))), "")).file, "new");
  expect(partOf(filledTwice.file).match(LOOK)).toHaveLength(1);
  const lines = await one(word(control(1, para(bold) + para(bold), { kind: "<w:richText/>" })), "new\ntwo");
  expect(partOf(lines.file).match(LOOK)).toHaveLength(2);
  const own = para(control(1, run("Click"), { hint: true })).replace("<w:sdtPr>", '<w:sdtPr><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr>');
  expect(partOf((await one(word(own), "new")).file).match(LOOK)).toHaveLength(1);
});

test("a comment on what a field takes in the same call stands on the new words", async () => {
  const file = word(para(run("Berth ") + control(1, run("4"))));
  const [line] = await linesOf(file);
  const r = await changed(file, [{ comment: line?.line ?? "", on: "NEW 7", text: "Sure?" }, { field: "fld:1", value: "NEW 7" }]);
  expect(r.changes.map((c) => [c.kind, c.edit])).toEqual([["text", 1], ["commented", 0]]);
  expect((await linesOf(r.file))[0]?.comments[0]?.on).toBe('⟦control "NEW 7"⟧');
});

test("words with a line's end of another sort keep their line in what is read", async () => {
  const file = word(para(run("One\u2028two")) + para(control(1, run("a"))));
  expect((await linesOf(file)).map((l) => l.text)).toEqual(["One\u2028two", '⟦control "a"⟧']);
  expect((await one(file, "a\u2028b")).field?.value).toBe("a\nb");
});

test("a tracked value written over one's own is one change, which can be decided", async () => {
  const file = word(para(run("Boat: ") + control(1, run("Petrel"), { title: "Boat" })));
  const first = await changed(file, [{ field: "fld:1", value: "Skua" }], { tracked: true });
  const second = await changed(first.file, [{ field: "fld:1", value: "Tern" }], { tracked: true, now: new Date("2027-03-02T10:00:00Z") });
  expect(await texts(await decided(second.file, "accept"))).toEqual(['Boat: ⟦control "Tern"⟧']);
  expect(await texts(await decided(second.file, "reject"))).toEqual(await texts(file));
});
