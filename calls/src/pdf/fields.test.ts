// The fields of a PDF's form set by a program: by name, with every look drawn, and nothing else of the file touched.
import { expect, test } from "vitest";
import { change } from "../index.ts";
import { changed, latin1, part, reading, refused, said } from "./testing/calls.ts";
import { BOX_LOOKS, checkbox, pdf, stream, textField } from "./testing/pdf.ts";

const FORM = pdf(
  [
    {
      text: [
        { at: [72, 100], words: "Boat" },
        { at: [90, 130], words: "Insured" },
        { at: [72, 160], words: "Berth" },
        { at: [72, 190], words: "Fee" },
        { at: [72, 220], words: "Tax" },
        { at: [72, 250], words: "Total" },
      ],
      on: [
        { box: [120, 88, 200, 16], keys: textField("boat.name", "Heron") },
        { box: [72, 120, 12, 12], keys: checkbox("insured") },
        { box: [120, 148, 100, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (berth) /Opt [[(a) (Berth A)] [(b) (Berth B)]] /DA (/Helv 11 Tf 0 g) /F 4" },
        { box: [120, 178, 100, 16], keys: textField("fee", "100") },
        { box: [120, 208, 100, 16], keys: textField("tax", "20") },
        { box: [120, 238, 100, 16], keys: textField("total", "120", '/AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array \\("fee", "tax"\\)\\);) >> >>') },
      ],
    },
  ],
  { objects: BOX_LOOKS },
);

test("a text, a tick and a choice are set by the field's name, and the answer has each change", async () => {
  const r = await changed(FORM, [
    { field: "boat.name", value: "Curlew" },
    { field: "insured", value: true },
    { field: "berth", value: "Berth B" },
  ]);
  expect(said(r.changes)).toEqual([
    { kind: "text", was: "Boat: Heron", now: "Boat: Curlew", edit: 0 },
    { kind: "text", was: "Insured: unchecked", now: "Insured: checked", edit: 1 },
    { kind: "text", was: "Berth [one of: Berth A | Berth B]:", now: "Berth [one of: Berth A | Berth B]: Berth B", edit: 2 },
  ]);
  expect(part(await reading(r.file), "fields").map((f) => f.value).slice(0, 3)).toEqual(["Curlew", true, "b"]);
  expect(r.changes[0]).toMatchObject({ part: "fields", field: "boat.name", page: 1, box: [120, 88, 200, 16] });
  // The values alone stand beside the lines.
  expect(r.changes.map((c) => [c.held, c.holds])).toEqual([
    [{ value: "Heron", shown: "Heron" }, { value: "Curlew", shown: "Curlew" }],
    [{ value: false, shown: "" }, { value: true, shown: "checked" }],
    [{ value: null, shown: "" }, { value: "b", shown: "Berth B" }],
  ]);
});

test("what a new value replaces is nowhere in the file, and a value put in an empty field is added after the bytes given", async () => {
  const over = await changed(FORM, [{ field: "boat.name", value: "Curlew" }]);
  expect(over.written).toBe("whole");
  expect(latin1(over.file)).not.toContain("Heron");
  const first = await changed(FORM, [{ field: "berth", value: "a" }]);
  expect(first.written).toBe("added");
  expect(first.file.slice(0, FORM.length)).toEqual(FORM);
});

test("a sum that the form works out follows, and says so", async () => {
  const r = await changed(FORM, [{ field: "fee", value: 130 }]);
  expect(said(r.changes)).toEqual([
    { kind: "text", was: expect.stringMatching(/^Fee.*: 100$/u), now: expect.stringMatching(/^Fee.*: 130$/u), edit: 0 },
    { kind: "text", was: expect.stringMatching(/^Total \[.*\]: 120$/u), now: expect.stringMatching(/: 150$/u), followed: true },
  ]);
});

test("null empties a field, and a value it has already changes nothing", async () => {
  const r = await changed(FORM, [
    { field: "boat.name", value: null },
    { field: "fee", value: "100" },
  ]);
  expect(said(r.changes)).toEqual([{ kind: "text", was: "Boat: Heron", now: "Boat:", edit: 0 }]);
  expect(r.notes).toMatchObject([{ code: "nothing_to_change" }]);
  const none = await changed(FORM, [{ field: "fee", value: "100" }]);
  expect([none.file, none.written]).toEqual([FORM, "as_given"]);
});

test("a field's line takes its value as read writes it, and removing the line empties it", async () => {
  const lines = part(await reading(FORM), "fields");
  const line = (field: string): string => lines.find((l) => l.field === field)?.line ?? "";
  const r = await changed(FORM, [
    { line: line("boat.name"), text: "Boat: Curlew" },
    { line: line("insured"), text: "Insured: checked" },
    { remove: line("tax") },
  ]);
  expect(part(await reading(r.file), "fields").map((f) => f.value).slice(0, 2)).toEqual(["Curlew", true]);
  expect(r.changes.map((c) => c.edit)).toEqual([0, 1, 2, undefined]);
});

test("an edit that cannot be made refuses the call with why, or alone where the call allows it", async () => {
  const codes = async (field: string, value: never): Promise<string | undefined> => (await refused(FORM, [{ field, value }]))[0]?.code;
  expect(await codes("boat.nmae", "Curlew" as never)).toBe("field_not_found");
  expect(await codes("berth", "Berth C" as never)).toBe("value_not_a_choice");
  expect(await codes("insured", "maybe" as never)).toBe("value_unread");
  expect(await codes("boat.name", { text: "Curlew" } as never)).toBe("value_unread");
  expect((await refused(FORM, [{ field: "total", value: 5 }]))[0]).toMatchObject({ edit: 0, code: "field_fixed" });
  const r = await changed(FORM, [{ field: "berth", value: "Berth C" }, { field: "boat.name", value: "Curlew" }], { allOrNothing: false });
  expect(r.refused).toEqual([{ edit: 0, code: "value_not_a_choice", said: '"Berth C" is none of the choices of "berth": "Berth A", "Berth B".' }]);
  expect(r.changes.map((c) => c.edit)).toEqual([1]);
});

test("a choice that the form sets by default can be emptied", async () => {
  const file = pdf([{ on: [{ box: [72, 88, 100, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (berth) /Opt [(North) (South)] /V (North) /DV (North) /DA (/Helv 11 Tf 0 g) /F 4" }] }]);
  const r = await changed(file, [{ field: "berth", value: null }]);
  expect(part(await reading(r.file), "fields")[0]?.value).toBeNull();
});

test("letters that the form's typeface lacks are drawn in one that has them, and refused where none at hand has", async () => {
  const r = await changed(FORM, [{ field: "boat.name", value: "Łódź" }]);
  expect(part(await reading(r.file), "fields")[0]?.value).toBe("Łódź");
  expect(latin1(r.file)).toMatch(/\/BaseFont \/[A-Z]{6}\+LiberationSans/u);
  expect((await refused(FORM, [{ field: "boat.name", value: "船" }]))[0]).toMatchObject({ edit: 0, code: "letters_missing" });
});

/** A form that its owner certified, with `p` for what may be done after it: nothing (1), or values filled in (2). */
const certified = (p: 1 | 2): Uint8Array =>
  pdf(
    [{ on: [{ box: [120, 88, 200, 16], keys: textField("boat.name") }, { box: [120, 300, 200, 40], keys: "/Subtype /Widget /FT /Sig /T (office) /V {o0} /F 4", look: "0.5 g 0 0 200 40 re f" }] }],
    {
      objects: [`<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Berth office) /Contents <00> /ByteRange [0 200 210 300] /Reference [<< /Type /SigRef /TransformMethod /DocMDP /TransformParams << /Type /TransformParams /P ${p} /V /1.2 >> >>] >>`],
      catalog: "/Perms << /DocMDP {o0} >>",
    },
  );

test("a signed file takes the values its signature allows, after the signed bytes", async () => {
  const file = certified(2);
  const r = await changed(file, [{ field: "boat.name", value: "Heron" }]);
  expect([r.written, r.file.slice(0, file.length)]).toEqual(["added", file]);
  expect((await reading(r.file)).facts.signatures).toHaveLength(1);
});

test("a value that a signature forbids is refused, and with breakSignature written into the file without it", async () => {
  const file = certified(1);
  expect((await refused(file, [{ field: "boat.name", value: "Heron" }]))[0]).toMatchObject({ edit: 0, code: "signature_forbids" });
  const r = await changed(file, [{ field: "boat.name", value: "Heron" }], { breakSignature: true });
  expect(r.notes.map((n) => n.code)).toEqual(["signature_broken"]);
  expect(r.changes.map((c) => [c.field, c.edit ?? "followed"])).toEqual([["boat.name", 0], ["office", "followed"]]);
  expect((await reading(r.file)).facts).toMatchObject({ signatures: [], may: { fill: true, pages: true } });
});

test("a file whose cross-reference points at the wrong bytes takes a value, and is whole afterwards", async () => {
  const shifted = new Uint8Array([...new TextEncoder().encode("\n\n \n"), ...FORM]);
  const r = await changed(shifted, [{ field: "boat.name", value: "Curlew" }]);
  expect(part(await reading(r.file), "fields")[0]?.value).toBe("Curlew");
});

test("calls at once do not mix", async () => {
  const names = ["Curlew", "Tern", "Gull"];
  const all = await Promise.all(names.map((value) => change(FORM, [{ field: "boat.name", value }], { author: "" + value })));
  expect(await Promise.all(all.map(async (r) => (r.ok ? part(await reading(r.file), "fields")[0]?.value : null)))).toEqual(names);
});

/** A field whose script shows its number or date in one way, as programs that make forms write it. */
const shownBy = (format: string): string => `/AA << /F << /S /JavaScript /JS (${format.replace(/[()]/gu, "\\$&")}) >> /K << /S /JavaScript /JS (${format.replace("_Format", "_Keystroke").replace(/[()]/gu, "\\$&")}) >> >>`;
/** One field alone on a page, by its keys. */
const alone = (keys: string, h = 16): Uint8Array => pdf([{ on: [{ box: [72, 88, 200, h], keys }] }], { objects: BOX_LOOKS });
const only = async (file: Uint8Array): Promise<ReturnType<typeof part<"fields">>[number] | undefined> => part(await reading(file), "fields")[0];

test("a number is taken by its value, whatever marks its field writes one with", async () => {
  const comma = alone(textField("fee", "", shownBy('AFNumber_Format(2, 2, 0, 0, "", true);')));
  const point = alone(textField("fee", "", shownBy('AFNumber_Format(3, 0, 0, 0, "", true);')));
  const shown = async (file: Uint8Array, value: number): Promise<string | undefined> => (await only((await changed(file, [{ field: "fee", value }])).file))?.shown;
  expect(await Promise.all([0.125, 1234.5, 1e-7, -3].map((n) => shown(comma, n)))).toEqual(["0,13", "1.234,50", "0,00", "-3,00"]);
  expect(await Promise.all([1.25, 1.255, 0.125, 1234].map((n) => shown(point, n)))).toEqual(["1.250", "1.255", "0.125", "1,234.000"]);
  expect((await refused(point, [{ field: "fee", value: Number.NaN }]))[0]).toMatchObject({ code: "value_unread" });
  const filled = (await changed(point, [{ field: "fee", value: 1 }])).file;
  expect((await changed(filled, [{ field: "fee", value: 1 }])).notes).toMatchObject([{ code: "nothing_to_change" }]);
});

test("a year of two figures is one of the last century from 50 on", async () => {
  const file = alone(textField("born", "", shownBy('AFDate_FormatEx("dd.mm.yyyy");')));
  const born = async (value: string): Promise<string | undefined> => (await only((await changed(file, [{ field: "born", value }])).file))?.shown;
  expect([await born("03.04.68"), await born("03.04.24")]).toEqual(["03.04.1968", "03.04.2024"]);
});

test("a field's line of several lines keeps its value but for what is changed in it", async () => {
  const file = alone(textField("remarks", "Keys at:\nthe office", "/Ff 4096"), 60);
  const line = await only(file);
  expect(line?.text).toMatch(/\[several lines\]: Keys at:\\nthe office$/u);
  const again = async (from: Uint8Array, text: string): Promise<unknown> => (await only((await changed(from, [{ line: line?.line ?? "", text }])).file))?.value;
  expect(await again(file, `${line?.text}:`)).toBe("Keys at:\nthe office:");
  const path = (await changed(file, [{ field: "remarks", value: "C:\\new\nplan" }])).file;
  expect(await again(path, `${(await only(path))?.text}s`)).toBe("C:\\new\nplans");
});

test("blanks of every kind are drawn as blanks, accents with their letters, and the value stays as it was given", async () => {
  const value = "12\u202f000\u00a0kr\tcafe\u0301";
  const r = await changed(FORM, [{ field: "boat.name", value }]);
  expect(part(await reading(r.file), "fields")[0]?.value).toBe(value);
  expect(latin1(r.file)).not.toMatch(/LiberationSans/u);
});

test("a list is scrolled to the choice made in it", async () => {
  const file = alone("/Subtype /Widget /FT /Ch /T (month) /Opt [(January) (February) (March) (April) (May) (June) (July)] /DA (/Helv 10 Tf 0 g) /F 4", 30);
  const r = await changed(file, [{ field: "month", value: "June" }]);
  expect((await only(r.file))?.value).toBe("June");
  expect(latin1(r.file)).toMatch(/\/TI 5/u);
});

test("choices that show the same words are told apart by their values, and what a line shows is taken before what another stores", async () => {
  const file = alone("/Subtype /Widget /FT /Ch /Ff 131072 /T (pier) /Opt [[(1) (2)] [(2) (3)] [(n) (Mole)] [(s) (Mole)]] /DA (/Helv 10 Tf 0 g) /F 4");
  const line = await only(file);
  const [no] = await refused(file, [{ field: "pier", value: "Mole" }]);
  expect(no).toMatchObject({ code: "value_unread", said: expect.stringContaining('"n" or "s"') });
  expect((await only((await changed(file, [{ field: "pier", value: "s" }])).file))?.value).toBe("s");
  expect((await only((await changed(file, [{ field: "pier", value: "2" }])).file))?.value).toBe("2");
  expect((await only((await changed(file, [{ line: line?.line ?? "", text: `${line?.text} 2` }])).file))?.value).toBe("1");
});

test("what is empty already is no change, even where a choice cannot be taken back", async () => {
  const file = alone(`${checkbox("size")} /Ff 49152`);
  expect((await changed(file, [{ field: "size", value: false }])).notes).toMatchObject([{ code: "nothing_to_change" }]);
});

test("a field for a number that says so only in its label takes words", async () => {
  const file = pdf([{ text: [{ at: [72, 100], words: "Fee in \u20ac" }], on: [{ box: [140, 88, 200, 16], keys: textField("fee") }] }]);
  expect((await only((await changed(file, [{ field: "fee", value: "none this year" }])).file))?.value).toBe("none this year");
});

test("a letter wider than its cell is drawn all the same", async () => {
  const file = pdf([{ on: [{ box: [72, 88, 50, 16], keys: textField("code", "", "/Ff 16777216 /MaxLen 10") }] }]);
  expect((await only((await changed(file, [{ field: "code", value: "WMWMWMWMWM" }])).file))?.value).toBe("WMWMWMWMWM");
});

test("fields that share one name are set together, and read says which fields are not written", async () => {
  const file = pdf([{ on: [{ box: [72, 88, 100, 16], keys: textField("name") }, { box: [72, 188, 100, 16], keys: textField("name") }, { box: [72, 288, 100, 16], keys: textField("word", "", "/Ff 8192") }] }]);
  const r = await changed(file, [{ field: "name", value: "Heron" }]);
  expect(part(await reading(r.file), "fields").map((f) => [f.value, f.fixed === null])).toEqual([["Heron", true], ["Heron", true], [null, false]]);
  expect(r.changes.map((c) => c.edit)).toEqual([0, 0]);
});

/** A form whose values stand in its XFA data as well, which is `data` in the blank file. */
function twice(data: string): Uint8Array {
  const at = "form1[0].Page1[0].";
  const field = (name: string): string => `<field name="${name}"/>`;
  const boat = `<subform name="Boat">${field("name")}${field("name")}</subform>`;
  const template = `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="form1"><subform name="Page1"><bind match="none"/>${field("owner")}${boat}${boat}${field("berth")}</subform></subform></template>`;
  return pdf(
    [{ on: ["owner[0]", "Boat[0].name[0]", "Boat[1].name[0]", "Boat[1].name[1]", "berth[0]"].map((name, k) => ({ box: [120, 88 + 30 * k, 200, 16] as const, keys: textField(`${at}${name}`, name === "Boat[1].name[0]" ? "Heron" : "") })) }],
    {
      catalog: "/AcroForm << /Fields [{m0} {m1} {m2} {m3} {m4}] /XFA [(template) {o0} (datasets) {o1}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >>",
      objects: [stream("", template), stream("", `<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/">${data}<dd:dataDescription xmlns:dd="http://ns.adobe.com/data-description/"/></xfa:datasets>`)],
    },
  );
}
const dataIn = (file: Uint8Array): string => /.*(<xfa:data[ >].*<\/xfa:data>)/su.exec(latin1(file))?.[1] ?? "";

test.each(["<xfa:data/>", "<xfa:data></xfa:data>", "", "<xfa:data><form1/></xfa:data>", "<xfa:data>\n<form1></form1></xfa:data>"])("the first values of a form that keeps them twice have their places made in its data: %s", async (data) => {
  const at = "form1[0].Page1[0].";
  const one = await changed(twice(data), [{ field: `${at}Boat[1].name[1]`, value: "Curlew" }, { field: `${at}owner[0]`, value: "Ann <Teal>" }]);
  expect([one.notes, part(await reading(one.file), "fields").map((f) => f.value)]).toEqual([[], ["Ann <Teal>", null, "Heron", "Curlew", null]]);
  // A field without a place takes the nearest of its name, so all places are made, each with what its field has.
  expect(dataIn(one.file).replaceAll("\n", "")).toBe("<xfa:data><form1><owner>Ann &lt;Teal&gt;</owner><Boat><name></name><name></name></Boat><Boat><name>Heron</name><name>Curlew</name></Boat><berth></berth></form1></xfa:data>");
  const two = await changed(one.file, [{ field: `${at}berth[0]`, value: "North" }, { field: `${at}Boat[0].name[0]`, value: "Gull" }]);
  expect(dataIn(two.file).replaceAll("\n", "")).toBe("<xfa:data><form1><owner>Ann &lt;Teal&gt;</owner><Boat><name>Gull</name><name></name></Boat><Boat><name>Heron</name><name>Curlew</name></Boat><berth>North</berth></form1></xfa:data>");
});

test("a place that the data lacks comes after the others of its name", async () => {
  const r = await changed(twice("<xfa:data><form1><Boat><name>Gull</name><name/></Boat></form1></xfa:data>"), [{ field: "form1[0].Page1[0].Boat[1].name[0]", value: "Curlew" }]);
  expect(dataIn(r.file)).toBe("<xfa:data><form1><owner></owner><Boat><name>Gull</name><name/></Boat><Boat><name>Curlew</name><name></name></Boat><berth></berth></form1></xfa:data>");
});

test("a form whose second layer has no data part at all is filled, and the layer that could not follow is out", async () => {
  const none = latin1(twice("<xfa:data/>")).replace("(datasets)", "(localeSet)").replace("<xfa:datasets", "<xfa:localeset").replace("</xfa:datasets", "</xfa:localeset");
  const r = await changed(Uint8Array.from(none, (c) => c.charCodeAt(0)), [{ field: "form1[0].Page1[0].owner[0]", value: "Ann Teal" }]);
  expect([part(await reading(r.file), "fields")[0]?.value, r.notes.map((n) => n.code)]).toEqual(["Ann Teal", ["form_layer_taken_out"]]);
});
