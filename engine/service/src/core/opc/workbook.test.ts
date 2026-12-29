// A workbook as a package: what opens as one, what is refused, and that a sheet is read when it is asked for.
import { expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { workMeter } from "../xml/meter.ts";
import { transitionalType, type PackageKind } from "./kind.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { mainDocumentPart, openPackage, packageConformance, packageKind, partXml, savePackage } from "./package.ts";
import { sheetXml, SHEET_MAIN, workbook, workbookFiles, zip } from "./packages.fixture.ts";
import { replaceParts } from "./replace.ts";

const SHEET1 = "/xl/worksheets/sheet1.xml" as PartName;
/** Why it does not open, or its kind. */
const opens = (bytes: Uint8Array, kinds?: readonly PackageKind[]): string => {
  const r = openPackage(bytes, DEFAULT_LIMITS, kinds);
  return r.ok ? packageKind(r.doc) : r.refusal.reason;
};
function opened(bytes: Uint8Array) {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"], workMeter());
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.doc;
}

test("a workbook, a template and one with macros open and are saved as they were, and an .xlsb is refused by its name", () => {
  const ms = "application/vnd.ms-excel";
  for (const mainType of [SHEET_MAIN, "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml", `${ms}.sheet.macroEnabled.main+xml`, `${ms}.template.macroEnabled.main+xml`, `${ms}.addin.macroEnabled.main+xml`]) {
    const bytes = workbook({ mainType });
    const doc = opened(bytes);
    expect([packageKind(doc), mainDocumentPart(doc), savePackage(doc)]).toEqual(["spreadsheet", "/xl/workbook.xml", bytes]);
  }
  expect(opens(workbook({ mainType: `${ms}.sheet.binary.macroEnabled.main` }), ["spreadsheet"])).toBe("binary_workbook");
});

test("a call opens only the kinds it names", () => {
  const word = workbook({ mainType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" });
  expect([opens(workbook()), opens(word, ["spreadsheet"]), opens(workbook(), ["wordprocessing", "spreadsheet"])]).toEqual(["unsupported_main_part", "unsupported_main_part", "spreadsheet"]);
});

test("a sheet is read when it is first asked for, once, and a change of one reads no other", () => {
  const doc = opened(workbook({ sheets: 3 }));
  const cost = (of: typeof doc, part: string): number => {
    const meter = workMeter();
    expect(partXml(of, part, meter)?.ok).toBe(true);
    return meter.units;
  };
  expect([cost(doc, mainDocumentPart(doc)), cost(doc, SHEET1) > 0, cost(doc, SHEET1)]).toEqual([0, true, 0]);
  const r = replaceParts(doc, [{ part: SHEET1, text: sheetXml(4) }]);
  expect(r.ok && cost(r.doc, "/xl/worksheets/sheet2.xml") > 0).toBe(true);
});

test("a sheet whose XML breaks off is refused when it is read and never written; one with a document type or bytes that are no text does not open", () => {
  const read = partXml(opened(workbook({ sheet1: sheetXml(3).replace("</sheetData>", "") })), SHEET1);
  expect(read?.ok === false && [read.refusal.reason, read.refusal.detail.startsWith(`${SHEET1}: `)]).toEqual(["xml_malformed", true]);
  expect(replaceParts(opened(workbook()), [{ part: SHEET1, text: "<worksheet>" }])).toMatchObject({ ok: false, refusal: { reason: "xml_malformed" } });
  for (const before of ["", "<!-- a --><?pi x?>\n"]) expect(opens(workbook({ sheet1: sheetXml(3).replace("<worksheet", `${before}<!DOCTYPE worksheet [<!ENTITY a "a">]><worksheet`) }), ["spreadsheet"])).toBe("doctype_present");
  expect(opens(zip({ ...workbookFiles(), "xl/worksheets/sheet1.xml": Uint8Array.from([0x3c, 0x61, 0xff, 0x2f, 0x3e]) }), ["spreadsheet"])).toBe("xml_malformed");
});

test("a workbook saved as Strict opens and is saved as it was, its relationships read as the ordinary ones", () => {
  const bytes = workbook({ strict: true });
  const doc = opened(bytes);
  expect([packageConformance(doc), savePackage(doc), packageConformance(opened(workbook()))]).toEqual(["strict", bytes, "transitional"]);
  const [t, s] = ["http://schemas.openxmlformats.org/officeDocument/2006/relationships/", "http://purl.oclc.org/ooxml/officeDocument/relationships/"];
  expect([`${s}worksheet`, `${s}extendedProperties`, `${t}styles`].map((x) => transitionalType(x))).toEqual([`${t}worksheet`, `${t}extended-properties`, `${t}styles`]);
});
