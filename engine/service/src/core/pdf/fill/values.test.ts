// What a fill stores, by kind, and each refusal it names: through valueFor, the one entry every fill's value
// passes, on fields built as the form reader gives them.
import { describe, expect, test } from "vitest";
import type { FieldModel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef, PageKey } from "@agentic-office/types";
import { valueFor, type Reading } from "./values.ts";

const FLAGS: FieldModel["flags"] = {
  readOnly: false,
  required: false,
  noExport: false,
  multiline: false,
  comb: false,
  password: false,
  fileSelect: false,
  richText: false,
  editable: false,
  multiSelect: false,
  noToggleToOff: false,
  radiosInUnison: false,
};
const widget = (onState: string | null): FieldModel["widgets"][number] => ({
  ref: "9 0" as ObjRef,
  page: "o3" as PageKey,
  box: [0, 0, 100, 20],
  rect: { x0: 0, top: 0, x1: 100, bottom: 20 },
  visible: "yes",
  onState,
  appearance: "present",
  look: {
    da: "/Helv 0 Tf 0 g",
    font: null,
    fontName: "Helv",
    size: 0,
    color: "#000000",
    quadding: 0,
    rotate: 0,
    border: null,
    fill: null,
  },
});
function field(
  over: Partial<FieldModel> & { readonly flagsOver?: Partial<FieldModel["flags"]> } = {},
): FieldModel {
  const { flagsOver, ...rest } = over;
  return {
    anchor: "k7m2qx" as AnchorId,
    ref: "8 0" as ObjRef,
    fullName: "form1[0].Field[0]",
    kind: "text",
    value: { v: "empty" },
    defaultValue: null,
    flags: { ...FLAGS, ...flagsOver },
    maxLen: null,
    choices: [],
    format: null,
    calc: null,
    label: { text: "Field", source: "left", sure: true, alsoTooltip: null, hint: null },
    tooltip: null,
    widgets: [widget(null)],
    lockedBy: [],
    xfaNode: { kind: "none" },
    readersAgree: true,
    ...rest,
  };
}
const cx = {
  label: "Field",
  reading: (value: string): Reading => ({
    tool: "pdf.fill",
    input: { base: 0, fields: [{ field: "k7m2qx", value }] },
  }),
};

describe("a text field", () => {
  test("keeps text with no format as sent", () => {
    expect(valueFor(field(), cx, { t: "text", text: "00123" })).toMatchObject({
      ok: true,
      stored: { k: "text", text: "00123" },
      repaired: null,
    });
  });
  test("refuses a value longer than /MaxLen with the lengths", () => {
    expect(valueFor(field({ maxLen: 2 }), cx, { t: "text", text: "Oregon" })).toMatchObject({
      ok: false,
      reason: { code: "value_too_long", max: 2, got: 6 },
    });
  });
  test("refuses a line break in a one-line field, with the one reading as a whole call", () => {
    const r = valueFor(field(), cx, { t: "text", text: "418 Alder Way\nMarlow" });
    expect(r).toMatchObject({
      ok: false,
      reason: {
        code: "value_format",
        readings: [{ tool: "pdf.fill", input: { fields: [{ value: "418 Alder Way Marlow" }] } }],
      },
    });
  });
  test("strips spaces and dashes from digits too long for a comb (comb_stripped)", () => {
    const comb = field({ maxLen: 9, flagsOver: { comb: true } });
    expect(valueFor(comb, cx, { t: "text", text: "123-45-6789" })).toMatchObject({
      ok: true,
      stored: { k: "text", text: "123456789" },
      repaired: { rule: "comb_stripped", sent: "123-45-6789" },
    });
  });
  test("never strips a too-long value in a /MaxLen field with no format and no comb", () => {
    const short = field({ maxLen: 10 });
    expect(valueFor(short, cx, { t: "text", text: "503-555-0142" })).toMatchObject({
      ok: false,
      reason: { code: "value_too_long", max: 10, got: 12 },
    });
  });
  test("draws the value as its format shows it and stores it as the keystroke leaves it", () => {
    const money = field({
      format: { f: "number", decimals: 2, separators: 0, currency: "$", negative: "minus" },
    });
    expect(valueFor(money, cx, { t: "text", text: "1240" })).toMatchObject({
      stored: { k: "text", text: "1240.00" },
      drawing: { kind: "text", text: "$1,240.00" },
      repaired: { rule: "format_applied", sent: "1240" },
    });
  });
});

describe("fields no value fills", () => {
  test("a calculated field is refused as calculated before its read-only flag, naming its sources", () => {
    const total = field({
      flagsOver: { readOnly: true },
      calc: { kind: "simple", fn: "SUM", of: ["a6w1gk" as AnchorId] },
    });
    expect(valueFor(total, cx, { t: "text", text: "1" })).toMatchObject({
      ok: false,
      reason: { code: "calculated_field", from: ["a6w1gk"] },
    });
  });
  test("a signature and a read-only field say why", () => {
    expect(valueFor(field({ kind: "signature" }), cx, { t: "text", text: "x" })).toMatchObject({
      reason: { code: "read_only_field", why: "signature" },
    });
    expect(
      valueFor(field({ flagsOver: { readOnly: true } }), cx, { t: "text", text: "x" }),
    ).toMatchObject({ reason: { code: "read_only_field", why: "flag" } });
  });
});

describe("buttons and choices", () => {
  const box = field({
    kind: "checkbox",
    widgets: [widget("/1")],
    choices: [{ export: "/1", shown: "1" }],
  });
  test("a checkbox stores its own on-state, and off as /Off", () => {
    expect(valueFor(box, cx, { t: "check", on: true })).toMatchObject({
      stored: { k: "state", state: "/1" },
    });
    expect(valueFor(box, cx, { t: "check", on: false })).toMatchObject({
      stored: { k: "state", state: "/Off" },
    });
  });
  const radio = field({
    kind: "radio",
    widgets: [widget("/0"), widget("/1")],
    choices: [
      { export: "/0", shown: "Owner" },
      { export: "/1", shown: "Tenant" },
    ],
  });
  test("a radio takes a button by its printed words (choice_folded)", () => {
    expect(valueFor(radio, cx, { t: "text", text: "tenant" })).toMatchObject({
      stored: { k: "state", state: "/1" },
      repaired: { rule: "choice_folded", sent: "tenant" },
    });
  });
  test("a radio refuses words no button prints, listing every choice", () => {
    expect(valueFor(radio, cx, { t: "text", text: "Landlord" })).toMatchObject({
      reason: { code: "value_not_a_choice", choices: radio.choices },
    });
  });
  const list = field({
    kind: "list",
    choices: [
      { export: "LI", shown: "Low income" },
      { export: "SR", shown: "Senior" },
    ],
  });
  test("a single-choice list refuses two choices; a multi-select list takes them", () => {
    expect(valueFor(list, cx, { t: "choose", exports: ["LI", "SR"] })).toMatchObject({
      reason: { code: "value_not_a_choice" },
    });
    const multi = { ...list, flags: { ...list.flags, multiSelect: true } };
    expect(valueFor(multi, cx, { t: "choose", exports: ["LI", "SR"] })).toMatchObject({
      stored: { k: "chosen", exports: ["LI", "SR"] },
      drawing: { kind: "rows", chosen: [0, 1] },
    });
  });
  test("an editable drop-down takes text that is no choice", () => {
    const combo = field({
      kind: "combo",
      flagsOver: { editable: true },
      choices: [{ export: "25", shown: "25%" }],
    });
    expect(valueFor(combo, cx, { t: "text", text: "33%" })).toMatchObject({
      stored: { k: "chosen", exports: ["33%"] },
    });
  });
});
