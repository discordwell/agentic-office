import { describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS } from "./limits.ts";
import { openPackage, savePackage } from "./package.ts";
import { compoundFile, reversedRecords, sheetXml, workbook } from "./packages.fixture.ts";
import { replaceParts } from "./replace.ts";

const SHEET1 = "/xl/worksheets/sheet1.xml" as PartName;

function saved(bytes: Uint8Array): Uint8Array {
  const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!r.ok) throw new Error(`${r.refusal.reason}: ${r.refusal.detail}`);
  return savePackage(r.doc);
}

/** Each local record's bytes, in the order they lie in the archive. */
function localsInOrder(archive: Uint8Array): string[] {
  const v = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  const end = archive.length - 22 - v.getUint16(archive.length - 2, true);
  const out: { at: number; bytes: string }[] = [];
  for (let k = 0, p = v.getUint32(end + 16, true); k < v.getUint16(end + 10, true); k++) {
    const at = v.getUint32(p + 42, true);
    const size =
      30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true) + v.getUint32(p + 20, true);
    out.push({ at, bytes: archive.subarray(at, at + size).join() });
    p += 46 + v.getUint16(p + 28, true) + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return out.sort((a, b) => a.at - b.at).map((r) => r.bytes);
}

describe("the source's record order", () => {
  test("an archive whose local records lie in another order than its directory saves byte-identical", () => {
    const bytes = reversedRecords(workbook());
    expect(bytes).not.toEqual(workbook());
    expect(saved(bytes)).toEqual(bytes);
  });

  test("an edit keeps every other local record where the source held it", () => {
    const bytes = reversedRecords(workbook({ sheets: 3 }));
    const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const e = replaceParts(r.doc, [{ part: SHEET1, text: sheetXml(7) }]);
    if (!e.ok) throw new Error(e.refusal.detail);
    const before = localsInOrder(bytes);
    const after = localsInOrder(savePackage(e.doc));
    expect(after).toHaveLength(before.length);
    expect(after.filter((x, k) => x !== before[k])).toHaveLength(1);
  });

  test("a new part goes after every record the source held", () => {
    const bytes = reversedRecords(workbook());
    const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const e = replaceParts(r.doc, [
      { part: "/xl/extra.bin" as PartName, bytes: Uint8Array.of(1, 2) },
    ]);
    if (!e.ok) throw new Error(e.refusal.detail);
    const after = localsInOrder(savePackage(e.doc));
    expect(after.slice(0, -1)).toEqual(localsInOrder(bytes));
  });
});

describe("bytes after the end record", () => {
  test.each([[[0x0a]], [[0x0d, 0x0a]], [Array.from({ length: 300 }, (_, k) => k % 256)]])(
    "a package followed by %j opens and saves byte-identical",
    (tail) => {
      const bytes = new Uint8Array([...workbook(), ...tail]);
      expect(saved(bytes)).toEqual(bytes);
    },
  );

  test("stray bytes that hold an end record signature still give back the real one", () => {
    const bytes = new Uint8Array([...workbook(), 0x50, 0x4b, 0x05, 0x06, 1, 2, 3]);
    expect(saved(bytes)).toEqual(bytes);
  });

  test("a cut archive is still refused", () => {
    const bytes = workbook();
    const r = openPackage(bytes.subarray(0, bytes.length - 30), DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("zip_malformed");
  });
});

describe("OLE2 files", () => {
  const encrypted = compoundFile(["EncryptionInfo", "EncryptedPackage"]);
  const xls = compoundFile(["Workbook"]);

  test.each([[["spreadsheet"] as const], [["wordprocessing"] as const]])(
    "an encrypted package is refused as encrypted when %j is accepted",
    (accept) => {
      const r = openPackage(encrypted, DEFAULT_LIMITS, accept);
      expect(r.ok ? "opened" : r.refusal.reason).toBe("encrypted");
    },
  );

  test("an OLE2 file with no EncryptionInfo stream is a binary workbook to a workbook open", () => {
    const r = openPackage(xls, DEFAULT_LIMITS, ["spreadsheet"]);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("binary_workbook");
  });

  test("to a Word-only open it is no archive", () => {
    const r = openPackage(xls, DEFAULT_LIMITS);
    expect(r.ok ? "opened" : r.refusal.reason).toBe("zip_malformed");
  });

  test("a directory chain that loops or runs past the file ends, and names no encryption", () => {
    const looped = new Uint8Array(xls);
    new DataView(looped.buffer).setUint32(512 + 4, 1, true);
    const cut = encrypted.subarray(0, 1024 + 64);
    const reasons = [looped, cut].map((bytes) => {
      const r = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
      return r.ok ? "opened" : r.refusal.reason;
    });
    expect(reasons).toEqual(["binary_workbook", "binary_workbook"]);
  });
});
