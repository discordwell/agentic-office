import { BOX_LOOKS, checkbox, pdf, stream, textField, type Annot, type Text } from "@agentic-office/calls/pdf/testing/pdf";
import { latin1, values } from "@agentic-office/calls/pdf/testing/calls";
import { expect, test } from "vitest";
import { fill, objectWith, opened, saved, type Folder } from "./testing/folder.ts";

const at = (x: number, y: number, words: string, size = 11): Text => ({ at: [x, y], words, size });
const box = (x: number, y: number, w: number, keys: string, h = 16): Annot => ({ box: [x, y, w, h], keys });
const SUM = '/AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array \\("fee", "tax"\\)\\);) >> >>';
const MONEY = '/AA << /F << /S /JavaScript /JS (AFNumber_Format\\(2, 0, 0, 0, "$", true\\);) >> >>';
const FORM = pdf(
  [{
    text: [at(72, 100, "Boat"), at(90, 130, "Insured"), at(72, 160, "Berth"), at(72, 190, "Fee"), at(72, 220, "Tax"), at(72, 250, "Total"), at(72, 280, "Remarks"), at(72, 340, "Yard"), at(72, 370, "Deposit")],
    on: [
      box(140, 88, 200, textField("boat", "Heron", "/Ff 2 /MaxLen 40")),
      box(72, 120, 12, checkbox("insured"), 12),
      box(140, 148, 100, "/Subtype /Widget /FT /Ch /Ff 131072 /T (berth) /Opt [[(a) (Berth A)] [(b) (Berth B)]] /DA (/Helv 11 Tf 0 g) /F 4"),
      box(140, 178, 100, textField("fee", "100")),
      box(140, 208, 100, textField("tax", "20")),
      box(140, 238, 100, textField("total", "120", SUM)),
      box(140, 268, 200, textField("remarks", "Keys at:\nthe office", "/Ff 4096"), 50),
      box(140, 328, 60, textField("yard", "Yard 4", "/DV (Yard 4)")),
      box(140, 358, 100, textField("deposit", "", MONEY)),
    ],
  }],
  { objects: BOX_LOOKS },
);
const lines = (f: Folder): string[] => f.text("fields.md").split("\n").filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""));

test("fields.md has a line for each field: its label, what it takes, and its value, that of a box as checked or unchecked", async () => {
  expect(lines(await opened(FORM))).toEqual([
    "Boat [at most 40 characters, required]: Heron",
    "Insured: unchecked",
    "Berth [one of: Berth A | Berth B]:",
    "Fee (label uncertain): 100",
    "Tax (label uncertain): 20",
    'Total [sum of "Fee" and "Tax", computed by the tools, cannot be filled]: 120',
    "Remarks [several lines]: Keys at:\\nthe office",
    "Yard [prints the form's default text]: Yard 4",
    "Deposit [$ with 2 decimals]:",
  ]);
});

test("a save writes the lines that changed, works out the sum, says each with what it was, and every line keeps its anchor", async () => {
  const f = await opened(FORM);
  const s = await saved(f, { fields: fill({ Boat: "", Insured: "checked", Berth: "Berth B", Fee: "130", Remarks: "Keys at:\\nthe shed", Yard: "" }) });
  expect((await values(s.bytes)).slice(0, 8)).toEqual([null, true, "b", "130", "20", "150", "Keys at:\nthe shed", null]);
  for (const said of ['Boat: "Heron" → ""', 'Berth: "" → Berth B [b]', 'Fee: "100" → "130"', "Total, computed again: 120 → 150"]) expect(s.said).toContain(said);
  expect(s.text("fields.md").match(/^\{\w+\}/gmu)).toEqual(f.text("fields.md").match(/^\{\w+\}/gmu));
  expect([s.line("fields.md", "Yard"), s.left]).toEqual([expect.not.stringContaining("default"), []]);
});

test("a line that cannot be written stays as it was typed and is told by its number, the rest is written, and a line that was deleted comes back", async () => {
  const f = await opened(FORM);
  const s = await saved(f, { fields: (t) => fill({ Berth: "Berth C", Total: "9", Fee: "one or two", Tax: "25" })(t).replace(/.*Yard.*\n/u, "") });
  expect((await values(s.bytes)).slice(2, 6)).toEqual([null, "one or two", "25", "25"]);
  expect(s.said).toMatch(/Not written:\n(?:.*\n)*.*fields\.md line 5 Berth.*Berth A \| Berth B/u);
  expect([s.line("fields.md", "Berth"), s.line("fields.md", "Yard")]).toEqual([expect.stringMatching(/: Berth C$/u), expect.stringMatching(/: Yard 4$/u)]);
});

test("an amount is stored as the plain number and shown as the form shows it, and the save says so where that is not what was typed", async () => {
  const deposit = async (typed: string): Promise<string> => (await saved(await opened(FORM), { fields: fill({ Deposit: typed }) })).said.split("\n").find((l) => l.includes(" Deposit:")) ?? "";
  expect([await deposit("$1,234.50"), await deposit("1,234.5"), await deposit("1234.50")].map((l) => l.replace(/^.*Deposit: "" → /u, ""))).toEqual([
    '"$1,234.50"; stored as "1234.50"',
    '"$1,234.50"; stored as "1234.50", from "1,234.5"',
    '"$1,234.50"',
  ]);
});

/** A slip with one box of 8 pt text, 160 points wide, in a ruled cell from `x0` to `x1`. */
const slip = (x0: number, x1: number, more = ""): Uint8Array =>
  pdf([{ drawn: `0.5 w ${x0} 640 ${x1 - x0} 24 re S`, text: [at(40, 193, "Lent", 9)], on: [box(120, 182, 160, textField("lent", "Dibber", more).replace("11 Tf", "8 Tf"))] }]);
const LONG = "Billhook with its leather sheath, both whetstones, the spare ash handle and the tin of blade oil";
/** The box as the file has it last: its flags, its place and the size of its text. */
function lent({ bytes }: Folder): (string | undefined)[] {
  return [/\/Ff (\d+)/u, /\/Rect ?\[ ?([^\]]*?) ?\]/u, /([\d.]+) Tf/u].map((r) => r.exec(objectWith(bytes, "/T (lent)"))?.[1]);
}

test("a value too long for its box has the box widened in the cell round it, or goes on in lines, and a short one after it has the form's own box again", async () => {
  const [roomy, close] = [await opened(slip(116, 386)), await opened(slip(120, 280, "/Ff 2"))];
  const wide = await saved(roomy, { fields: fill({ Lent: "Billhook, leather sheath, both whetstones and blade oil" }) });
  const lines = await saved(close, { fields: fill({ Lent: LONG }) });
  expect([lent(wide), lent(lines)]).toEqual([[undefined, expect.stringMatching(/^120 644 3[2-6]\d(?:\.\d+)? 660$/u), "8"], ["4098", "120 644 280 660", expect.stringMatching(/^4\.\d$/u)]]);
  expect([wide.said, lines.said]).toEqual([expect.stringContaining("its box widened within the printed cell"), expect.stringMatching(/at 4\.\d pt.*now set to wrap/u)]);
  for (const [long, form] of [[wide, roomy], [lines, close]] as const) {
    const back = await saved(long, { fields: fill({ Lent: "Billhook" }) });
    expect(lent(back)).toEqual(lent(form));
    expect(back.said).toMatch(/its box is (?:the size the form gave it again|one line again, as the form had it)/u);
  }
});

test("a value of which the box shows a part alone is written, and left to fix with what is cut off", async () => {
  const s = await saved(await opened(slip(120, 280)), { fields: fill({ Lent: `${LONG}; ${LONG}; ${LONG}; the last word` }) });
  expect([s.said, s.left]).toEqual([expect.stringMatching(/the last word" is cut off/u), [expect.stringMatching(/^Left to fix: fields\.md line 3 Lent/u)]]);
  expect(s.said).not.toContain("nothing more needs checking");
});

const SECOND = (script: string): string => `<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="form1"><subform name="Page1"><bind match="none"/><field name="NAME"/><field name="SUM">${script}</field><field name="REMARK"><bind match="none"/></field></subform></subform></template>`;
/** A form that has its fields a second time in a layer that Acrobat draws in their place, the remark with no place in its data. */
const twice = (script = ""): Uint8Array =>
  pdf([{ text: [at(40, 100, "Full name"), at(40, 130, "Remarks")], on: ["NAME", "REMARK"].map((name, i) => box(200, 88 + 30 * i, 200, `${textField(`${name}[0]`)} /Parent {o1}`)) }], {
    catalog: "/AcroForm << /Fields [{o0}] /XFA [(template) {o2} (datasets) {o3}] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 3 0 R >> >> >> /Perms << /UR3 {o4} >>",
    objects: [
      "<< /T (form1[0]) /Kids [{o1}] >>",
      "<< /T (Page1[0]) /Parent {o0} /Kids [{m0} {m1}] >>",
      stream("", SECOND(script)),
      stream("", '<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><form1><NAME/></form1></xfa:data></xfa:datasets>'),
      "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference [<< /Type /SigRef /TransformMethod /UR3 /TransformParams << /Type /TransformParams /Form [/FillIn] /V /2.2 >> >>] /ByteRange [0 10 20 10] /Contents <00> >>",
    ],
  });

test("a form that has its fields twice shows a new value in every viewer: the second layer has it too, or is taken out, and where a script of that layer holds it the save says who will not see it", async () => {
  const remark = { fields: fill({ "Full name": "Ada Sample", Remarks: "Keep the earlier one" }) };
  const [both, out, held] = [await saved(await opened(twice()), { fields: fill({ "Full name": "Ada Sample" }) }), await saved(await opened(twice()), remark), await saved(await opened(twice("<calculate><script>1 + 1</script></calculate>")), remark)];
  const last = (f: Folder): string => objectWith(f.bytes, "/Type /Catalog");
  expect([both, out, held].map((f) => [last(f).includes("/XFA"), last(f).includes("/UR3"), latin1(f.bytes).includes("<NAME>Ada Sample</NAME>")])).toEqual([[true, true, true], [false, false, false], [true, true, true]]);
  expect(out.said).toMatch(/no longer carries Reader's extended rights.*The form's XFA layer is taken out/su);
  expect(held.said).toMatch(/Kept only in the form's AcroForm layer[^\n]*Remarks[^\n]*will not show them/u);
});

/** A form that lets each viewer draw its fields, its typefaces an object of their own: a name with no look, and a box. */
const viewers = (more: readonly Annot[] = [], extra: readonly string[] = []): Uint8Array =>
  pdf([{ text: [at(72, 118, "Lane"), at(72, 140, "Taper")], on: [box(200, 106, 200, textField("lane", "Brannoc Ilsley")), box(300, 130, 12, checkbox("taper").replace("{o0}", "{o1}").replace("{o1} >> >>", "{o2} >> >>"), 12), ...more] }], {
    catalog: `/AcroForm << /Fields [{m0} {m1}${more.length > 0 ? " {m2}" : ""}] /NeedAppearances true /DR << /Font {o0} >> /DA (/Helv 0 Tf 0 g) >>`,
    objects: ["<< /Helv 3 0 R >>", ...BOX_LOOKS, ...extra],
  });

test("a box that a save ticks is ticked where the viewer draws it, and a form asks its viewers to draw it only while one of its fields has no look of its own", async () => {
  const f = await opened(viewers());
  const [ticked, named] = [await saved(f, { fields: fill({ Taper: "checked" }) }), await saved(f, { fields: fill({ Lane: "Quill" }) })];
  expect([ticked, named].map((s) => [objectWith(s.bytes, "/AcroForm").includes("/NeedAppearances true"), objectWith(s.bytes, "<< /Helv 3 0 R").includes("/ZaDb")])).toEqual([[true, true], [false, false]]);
  const bare = await saved(await opened(pdf([{ text: [at(90, 130, "Insured")], on: [box(72, 120, 12, "/Subtype /Widget /FT /Btn /T (insured) /V /Off /AS /Off /F 4", 12)] }])), { fields: fill({ Insured: "checked" }) });
  expect([objectWith(bare.bytes, "/T (insured)"), bare.line("fields.md", "Insured")]).toEqual([expect.stringMatching(/\/V \/Yes \/AS \/Yes.*\/N << \/Yes \d+ 0 R \/Off \d+ 0 R/u), expect.stringMatching(/: checked$/u)]);
});
