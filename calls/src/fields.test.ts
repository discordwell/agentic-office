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
    expect(r.notes).toEqual([]);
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
