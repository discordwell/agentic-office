import { describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { workMeter } from "../xml/meter.ts";
import { transitionalType } from "./kind.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import {
  mainDocumentPart,
  openPackage,
  packageConformance,
  packageKind,
  packagePart,
  partXml,
  savePackage,
} from "./package.ts";
import { sheetXml, SHEET_MAIN, workbook, workbookFiles, zip } from "./packages.fixture.ts";
import { replaceParts } from "./replace.ts";

const SHEET1 = "/xl/worksheets/sheet1.xml" as PartName;
const WORD_MAIN =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

/** Opened anew: the same bytes opened before would be the document they opened as, with what was read of it. */
function openWorkbook(bytes: Uint8Array) {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"], workMeter());
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return r.doc;
}

describe("the format switch", () => {
  test.each([
    SHEET_MAIN,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "application/vnd.ms-excel.template.macroEnabled.main+xml",
    "application/vnd.ms-excel.addin.macroEnabled.main+xml",
  ])("a workbook whose main part is %s opens as a spreadsheet and saves as it was", (type) => {
    const bytes = workbook({ mainType: type });
    const doc = openWorkbook(bytes);
    expect(packageKind(doc)).toBe("spreadsheet");
    expect(mainDocumentPart(doc)).toBe("/xl/workbook.xml");
    expect(savePackage(doc)).toEqual(bytes);
  });

  test("a call that names no kind opens Word only, and names the type it found", () => {
    const r = openPackage(workbook(), DEFAULT_LIMITS);
    expect(r.ok ? "opened" : r.refusal).toEqual({
      reason: "unsupported_main_part",
      detail: `the main document /xl/workbook.xml has content type ${SHEET_MAIN}`,
    });
  });

  test("a call that accepts workbooks refuses a Word document", () => {
    const r = openPackage(workbook({ mainType: WORD_MAIN }), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("unsupported_main_part");
  });

  test("a call may accept both kinds", () => {
    const r = openPackage(workbook(), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet"]);
    expect(r.ok && packageKind(r.doc)).toBe("spreadsheet");
  });

  test("an .xlsb is refused as a binary workbook", () => {
    const type = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
    const r = openPackage(workbook({ mainType: type }), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("binary_workbook");
  });
});

describe("lazy tokenizing", () => {
  test("opening a workbook tokenizes no worksheet; the first read of one does, and the next costs nothing", () => {
    const doc = openWorkbook(workbook({ sheets: 3 }));
    for (const k of [1, 2, 3]) {
      const name = `/xl/worksheets/sheet${k}.xml`;
      const first = workMeter();
      const read = partXml(doc, name, first);
      expect(read?.ok).toBe(true);
      expect(first.units).toBeGreaterThan(packagePart(doc, name)?.xml?.text.length ?? 0);
      const again = workMeter();
      partXml(doc, name, again);
      expect(again.units).toBe(0);
    }
  });

  test("the main part is tokenized at open", () => {
    const doc = openWorkbook(workbook());
    const meter = workMeter();
    expect(partXml(doc, mainDocumentPart(doc), meter)?.ok).toBe(true);
    expect(meter.units).toBe(0);
  });

  test("a worksheet that is not well formed opens, and its first read is refused", () => {
    const broken = sheetXml(3).replace("</sheetData>", "");
    const doc = openWorkbook(workbook({ sheet1: broken }));
    const read = partXml(doc, SHEET1);
    expect(read?.ok ? "read" : read?.refusal.reason).toBe("xml_malformed");
    expect(read?.ok === false && read.refusal.detail.startsWith(`${SHEET1}: `)).toBe(true);
    expect(() => packagePart(doc, SHEET1)?.xml?.tokens).toThrow(/xml_malformed/u);
  });

  test("a document type declaration in a worksheet's prolog is refused at open", () => {
    const sheet = sheetXml(3).replace(
      "<worksheet",
      '<!DOCTYPE worksheet [<!ENTITY a "a">]><worksheet',
    );
    const r = openPackage(workbook({ sheet1: sheet }), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("doctype_present");
  });

  test("a comment or instruction before the root hides no document type declaration from the scan", () => {
    const sheet = sheetXml(3).replace(
      "<worksheet",
      '<!-- a --><?pi x?>\n<!DOCTYPE worksheet [<!ENTITY a "a">]><worksheet',
    );
    const r = openPackage(workbook({ sheet1: sheet }), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("doctype_present");
  });

  test("a worksheet with bytes that are not UTF-8 is refused at open", () => {
    const files = {
      ...workbookFiles(),
      "xl/worksheets/sheet1.xml": Uint8Array.from([0x3c, 0x61, 0xff, 0x2f, 0x3e]),
    };
    const r = openPackage(zip(files), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("xml_malformed");
  });

  test("an edited worksheet that is not well formed is refused by replaceParts", () => {
    const doc = openWorkbook(workbook());
    const r = replaceParts(doc, [{ part: SHEET1, text: "<worksheet>" }]);
    expect(r.ok ? "written" : r.refusal.reason).toBe("xml_malformed");
  });

  test("an edit of one worksheet leaves every other worksheet untokenized", () => {
    // A workbook no other test opens: bytes opened a second time are the document they were, with what was read of it.
    const doc = openWorkbook(workbook({ sheets: 5 }));
    const r = replaceParts(doc, [{ part: SHEET1, text: sheetXml(4) }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const meter = workMeter();
    partXml(r.doc, "/xl/worksheets/sheet2.xml", meter);
    expect(meter.units).toBeGreaterThan(0);
    expect(packageKind(r.doc)).toBe("spreadsheet");
  });
});

describe("Strict files", () => {
  test("a Strict workbook opens, reads as Strict, and saves as it was", () => {
    const bytes = workbook({ strict: true });
    const doc = openWorkbook(bytes);
    expect(packageConformance(doc)).toBe("strict");
    expect(savePackage(doc)).toEqual(bytes);
    expect(packageConformance(openWorkbook(workbook()))).toBe("transitional");
  });

  test("Strict relationship types map to their transitional twins; others are unchanged", () => {
    const t = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const s = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    expect(transitionalType(`${s}worksheet`)).toBe(`${t}worksheet`);
    expect(transitionalType(`${s}extendedProperties`)).toBe(`${t}extended-properties`);
    expect(transitionalType(`${t}styles`)).toBe(`${t}styles`);
    const core =
      "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
    expect(transitionalType(core)).toBe(core);
  });
});
