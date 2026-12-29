// What a field takes and what it stores: one reading of what was typed, as the field's format writes it, or a refusal
// with every reading there is; and what a box shows of its value.
import { expect, test } from "vitest";
import { formOf, type Box } from "../testing/form.ts";

const js = (code: string): string => `<< /S /JavaScript /JS (${code.replace(/[()]/gu, "\\$&")}) >>`;
/** A text field of one line with a format of its own; `more` are more of its keys. */
const formatted = (name: string, format: string, more = ""): Box => ({
  name,
  at: [100, 100, 300, 118],
  keys: `/FT /Tx /DA (/Helv 9 Tf 0 g) ${format === "" ? "" : `/AA << /F ${js(format)} >>`} ${more}`,
});
const MONEY = 'AFNumber_Format(2, 0, 0, 0, "$", true);';

/** What the field stores of a value and what its box shows, or the refusal. */
async function kept(box: Box, value: string | string[]): Promise<unknown> {
  const out = (await formOf({ boxes: [box] })).fill({ [box.name]: value });
  if (out.ok) return out.facts.fields.map((f) => [f.stored, f.after.replace(/^"|"$/gu, "")])[0];
  return out.reason.code === "value_format" ? out.reason.readings.map((r) => (r.input as { fields: { value: string }[] }).fields[0]?.value) : out.reason.code;
}

test("a value is stored as its field's format writes it, and shown as the format shows it", async () => {
  for (const [format, typed, stored, shown] of [
    [MONEY, "$1,240", "1240.00", "$1,240.00"],
    [MONEY, "(5)", "-5.00", "-$5.00"],
    ['AFNumber_Format(2, 2, 2, 0, "", true);', "-1.240,5", "-1240,50", "(1.240,50)"],
    ["AFPercent_Format(0, 0);", "50%", "0.5", "50%"],
    ['AFDate_FormatEx("mm/dd/yyyy");', "2026-12-01", "12/01/2026", "12/01/2026"],
    ['AFDate_FormatEx("dd-mmm-yyyy");', "December 1, 2026", "01-Dec-2026", "01-Dec-2026"],
    ['AFTime_FormatEx("HH:MM");', "2:30 pm", "14:30", "14:30"],
    ["AFSpecial_Format(2);", "503-555-0142", "(503) 555-0142", "(503) 555-0142"],
    ['AFSpecial_KeystrokeEx("99-999-999");', "12345678", "12-345-678", "12-345-678"],
    ["", "00123", "00123", "00123"],
  ] as const)
    expect(await kept(formatted("Fee", format), typed), `${typed} by ${format}`).toEqual([stored, shown]);
});

test("what reads two ways is refused with both, each of which the field takes; what reads no way is refused with none", async () => {
  for (const [format, typed, readings] of [
    [MONEY, "1.240", ["1.24", "1240"]],
    ["AFPercent_Format(0, 0);", "50", ["50%", "5000%"]],
    ['AFDate_FormatEx("dd-mmm-yyyy");', "03/04/2027", ["04-Mar-2027", "03-Apr-2027"]],
    [MONEY, "\u20ac12", []],
    ['AFDate_FormatEx("mm/dd/yyyy");', "2026-02-30", []],
  ] as const) {
    const box = formatted("Fee", format);
    expect(await kept(box, typed), typed).toEqual(readings);
    for (const r of readings) expect(await kept(box, r)).toHaveLength(2);
  }
});

test("a value longer than its field, or of two lines in one of one line, is refused, but for the dashes of a row of cells", async () => {
  expect(await kept(formatted("State", "", "/MaxLen 2"), "Nevada")).toBe("value_too_long");
  expect(await kept(formatted("Phone", "", "/MaxLen 10"), "503-555-0142")).toBe("value_too_long");
  expect(await kept(formatted("Number", "", "/MaxLen 9 /Ff 16777216"), "123-45-6789")).toEqual(["123456789", "123456789"]);
  expect(await kept(formatted("Address", ""), "418 Alder Way\nTolvey")).toEqual(["418 Alder Way Tolvey"]);
});

test("a field that the form works out, that is read only or that is for a signature takes no value", async () => {
  const total = `/FT /Tx /Ff 1 /AA << /C ${js('AFSimple_Calculate("SUM", new Array("Wages"));')} >>`;
  const form = await formOf({
    boxes: [
      { name: "Wages", at: [100, 100, 300, 118] },
      { name: "Total", at: [100, 130, 300, 148], keys: total },
      { name: "Office", at: [100, 160, 300, 178], keys: "/FT /Tx /Ff 1" },
      { name: "Signed", at: [100, 190, 300, 208], keys: "/FT /Sig" },
    ],
    form: "/CO [101 0 R]",
  });
  const why = (name: string): unknown => {
    const out = form.fill({ [name]: "x" });
    return out.ok ? "written" : out.reason;
  };
  expect(why("Total")).toMatchObject({ code: "calculated_field", from: [form.field("Wages").anchor] });
  expect(why("Office")).toMatchObject({ code: "read_only_field", why: "flag" });
  expect(why("Signed")).toMatchObject({ code: "read_only_field", why: "signature" });
});

test("a choice is taken by the words it shows, a list takes several only where it may, and typed words only where it lets a person type", async () => {
  const choice = (name: string, flags: number): Box => ({ name, at: [100, 100, 300, 140], keys: `/FT /Ch /Ff ${flags} /DA (/Helv 9 Tf 0 g) /Opt [[(LI) (Low income)] [(SR) (Senior)]]` });
  expect(await kept(choice("Reason", 0), "low income")).toEqual(["LI", "Low income [LI]"]);
  expect(await kept(choice("Reason", 0), "Retired")).toBe("value_not_a_choice");
  expect(await kept(choice("Reason", 131072 + 262144), "Retired")).toEqual(["Retired", "Retired"]);
  expect([await kept(choice("Reason", 0), ["LI", "SR"]), await kept(choice("Reason", 2097152), ["LI", "SR"])]).toEqual(["value_not_a_choice", ["LI, SR", "Low income [LI], Senior [SR]"]]);
});

test("the buttons of one field are one choice by the words printed beside them", async () => {
  const form = await formOf({
    boxes: [{ name: "Attached", keys: "/FT /Btn /V /Off", buttons: [[[200, 90, 210, 100], "is"], [[260, 90, 270, 100], "isnot"]] }],
    runs: [
      { text: "A statement", x: 72, baseline: 100 },
      { text: "is", x: 214, baseline: 100 },
      { text: "is not attached.", x: 274, baseline: 100 },
    ],
  });
  expect(form.filled({ Attached: "is not attached." }).facts.fields[0]?.stored).toBe("/isnot");
  expect(form.filled({ Attached: "is" }).facts.fields[0]?.stored).toBe("/is");
  expect(form.fill({ Attached: "is lost" })).toMatchObject({ ok: false, reason: { code: "value_not_a_choice" } });
});

test("a field that holds blanks alone counts as empty", async () => {
  const form = await formOf({ boxes: [{ name: "Court", at: [100, 100, 300, 118], keys: "/FT /Tx /V (   ) /DA (/Helv 9 Tf 0 g)", held: "   " }] });
  expect(form.filled({ Court: "Eastern" }).facts.fields[0]).toMatchObject({ stored: "Eastern", guard: "empty" });
});
