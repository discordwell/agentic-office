// The fields of a PDF's form set by a program: by name, with every look drawn, and nothing else of the file touched.
import { expect, test } from "vitest";
import { change } from "../index.ts";
import { changed, latin1, part, reading, refused, said, values } from "./testing/calls.ts";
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

test("a text, a tick and a choice are set by the field's name, the answer has each change, and what was replaced is nowhere in the file", async () => {
  const r = await changed(FORM, [
    { field: "boat.name", value: "Curlew" },
    { field: "insured", value: true },
    { field: "berth", value: "Berth B" },
  ]);
  expect([r.written, latin1(r.file).includes("Heron")]).toEqual(["whole", false]);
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
  // Also a choice that the form sets by default.
  const file = pdf([{ on: [{ box: [72, 88, 100, 16], keys: "/Subtype /Widget /FT /Ch /Ff 131072 /T (berth) /Opt [(North) (South)] /V (North) /DV (North) /DA (/Helv 11 Tf 0 g) /F 4" }] }]);
  expect(await values((await changed(file, [{ field: "berth", value: null }])).file)).toEqual([null]);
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

test("a signed file takes the values its signature allows after the signed bytes, and others only where the caller lets the signature go", async () => {
  const signed = certified(2);
  const added = await changed(signed, [{ field: "boat.name", value: "Heron" }]);
  expect([added.written, added.file.slice(0, signed.length), (await reading(added.file)).facts.signatures.length]).toEqual(["added", signed, 1]);
  const file = certified(1);
  expect((await refused(file, [{ field: "boat.name", value: "Heron" }]))[0]).toMatchObject({ edit: 0, code: "signature_forbids" });
  const r = await changed(file, [{ field: "boat.name", value: "Heron" }], { breakSignature: true });
  expect(r.notes.map((n) => n.code)).toEqual(["signature_broken"]);
  expect(r.changes.map((c) => [c.field, c.edit ?? "followed"])).toEqual([["boat.name", 0], ["office", "followed"]]);
  expect((await reading(r.file)).facts).toMatchObject({ signatures: [], may: { fill: true, pages: true } });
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

test("a number is taken by its value, whatever marks its field writes one with, and a day by its field's order", async () => {
  const shown = async (format: string, value: number | string): Promise<string | undefined> => (await only((await changed(alone(textField("fee", "", shownBy(format))), [{ field: "fee", value }])).file))?.shown;
  const comma = 'AFNumber_Format(2, 2, 0, 0, "", true);';
  expect(await Promise.all([0.125, 1234.5, 1e-7, -3].map((n) => shown(comma, n)))).toEqual(["0,13", "1.234,50", "0,00", "-3,00"]);
  expect(await shown('AFDate_FormatEx("dd.mm.yyyy");', "03.04.68")).toBe("03.04.1968");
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

test("choices that show the same words are told apart by their values, and what a line shows is taken before what another stores", async () => {
  const file = alone("/Subtype /Widget /FT /Ch /Ff 131072 /T (pier) /Opt [[(1) (2)] [(2) (3)] [(n) (Mole)] [(s) (Mole)]] /DA (/Helv 10 Tf 0 g) /F 4");
  const line = await only(file);
  const [no] = await refused(file, [{ field: "pier", value: "Mole" }]);
  expect(no).toMatchObject({ code: "value_unread", said: expect.stringContaining('"n" or "s"') });
  expect((await only((await changed(file, [{ field: "pier", value: "s" }])).file))?.value).toBe("s");
  expect((await only((await changed(file, [{ field: "pier", value: "2" }])).file))?.value).toBe("2");
  expect((await only((await changed(file, [{ line: line?.line ?? "", text: `${line?.text} 2` }])).file))?.value).toBe("1");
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

test.each(["<xfa:data/>", "<xfa:data><form1/></xfa:data>"])("the first values of a form that keeps them twice have their places made in its data: %s", async (data) => {
  const at = "form1[0].Page1[0].";
  const one = await changed(twice(data), [{ field: `${at}Boat[1].name[1]`, value: "Curlew" }, { field: `${at}owner[0]`, value: "Ann <Teal>" }]);
  expect([one.notes, part(await reading(one.file), "fields").map((f) => f.value)]).toEqual([[], ["Ann <Teal>", null, "Heron", "Curlew", null]]);
  // A field without a place takes the nearest of its name, so all places are made, each with what its field has.
  expect(dataIn(one.file).replaceAll("\n", "")).toBe("<xfa:data><form1><owner>Ann &lt;Teal&gt;</owner><Boat><name></name><name></name></Boat><Boat><name>Heron</name><name>Curlew</name></Boat><berth></berth></form1></xfa:data>");
  const two = await changed(one.file, [{ field: `${at}berth[0]`, value: "North" }, { field: `${at}Boat[0].name[0]`, value: "Gull" }]);
  expect(dataIn(two.file).replaceAll("\n", "")).toBe("<xfa:data><form1><owner>Ann &lt;Teal&gt;</owner><Boat><name>Gull</name><name></name></Boat><Boat><name>Heron</name><name>Curlew</name></Boat><berth>North</berth></form1></xfa:data>");
});

test("a form whose second layer has no data part at all is filled, and the layer that could not follow is out", async () => {
  const none = latin1(twice("<xfa:data/>")).replace("(datasets)", "(localeSet)").replace("<xfa:datasets", "<xfa:localeset").replace("</xfa:datasets", "</xfa:localeset");
  const r = await changed(Uint8Array.from(none, (c) => c.charCodeAt(0)), [{ field: "form1[0].Page1[0].owner[0]", value: "Ann Teal" }]);
  expect([part(await reading(r.file), "fields")[0]?.value, r.notes.map((n) => n.code)]).toEqual(["Ann Teal", ["form_layer_taken_out"]]);
});
