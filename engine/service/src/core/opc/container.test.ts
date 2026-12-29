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

/** The archive as a writer leaves it that cannot know an entry's size beforehand: a ZIP64 field in each local header, `empty`, holding the sizes in its header's place, or after the data in 8 bytes each. */
function wide(archive: Uint8Array, how: "empty" | "deferred" | "after"): Uint8Array {
  const v = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  const end = archive.length - 22;
  const out: number[] = [];
  const directory: number[] = [];
  const little = (n: number, bytes: number): number[] => Array.from({ length: bytes }, (_, k) => (k < 4 ? (n >>> (8 * k)) & 0xff : 0));
  for (let k = 0, p = v.getUint32(end + 16, true); k < v.getUint16(end + 10, true); k++) {
    const [at, crc, packed, size, name] = [v.getUint32(p + 42, true), v.getUint32(p + 16, true), v.getUint32(p + 20, true), v.getUint32(p + 24, true), v.getUint16(p + 28, true)];
    const from = at + 30 + name + v.getUint16(at + 28, true);
    const flags = [how === "after" ? 8 : 0, 0];
    const sizes = { empty: [...little(crc, 4), ...little(packed, 4), ...little(size, 4)], deferred: [...little(crc, 4), ...Array.from({ length: 8 }, () => 0xff)], after: little(0, 12) }[how];
    const held = how === "deferred" ? [...little(size, 8), ...little(packed, 8)] : little(0, 16);
    directory.push(...archive.subarray(p, p + 8), ...flags, ...archive.subarray(p + 10, p + 30), 0, 0, ...archive.subarray(p + 32, p + 42), ...little(out.length, 4), ...archive.subarray(p + 46, p + 46 + name));
    out.push(...archive.subarray(at, at + 6), ...flags, ...archive.subarray(at + 8, at + 14), ...sizes, ...little(name, 2), 20, 0, ...archive.subarray(at + 30, at + 30 + name), 1, 0, 16, 0, ...held, ...archive.subarray(from, from + packed));
    if (how === "after") out.push(0x50, 0x4b, 7, 8, ...little(crc, 4), ...little(packed, 8), ...little(size, 8));
    p += 46 + name + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return Uint8Array.from([...out, ...directory, ...archive.subarray(end, end + 12), ...little(directory.length, 4), ...little(out.length, 4), 0, 0]);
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

describe("room for ZIP64 sizes in an archive that needs none", () => {
  test("a workbook whose local headers have it, empty or not, opens and saves byte-identical", () => {
    for (const how of ["empty", "deferred", "after"] as const) expect(saved(wide(workbook(), how)), how).toEqual(wide(workbook(), how));
  });

  test("a part written anew gives up the sizes of the old one", () => {
    const r = openPackage(wide(workbook(), "deferred"), DEFAULT_LIMITS, ["spreadsheet"]);
    if (!r.ok) throw new Error(r.refusal.detail);
    const e = replaceParts(r.doc, [{ part: SHEET1, text: sheetXml(7) }]);
    if (!e.ok) throw new Error(e.refusal.detail);
    const [now, was] = [savePackage(e.doc), wide(workbook(), "deferred")];
    expect(saved(now)).toEqual(now);
    expect(localsInOrder(now).filter((x) => x.includes(",1,0,16,0,"))).toHaveLength(localsInOrder(was).length - 1);
  });
});

describe("bytes after the end record", () => {
  test("they are given back, also where they hold the sign of an end record", () => {
    for (const tail of [[0x0d, 0x0a], Array.from({ length: 300 }, (_, k) => k % 256), [0x50, 0x4b, 0x05, 0x06, 1, 2, 3]]) {
      const bytes = new Uint8Array([...workbook(), ...tail]);
      expect(saved(bytes)).toEqual(bytes);
    }
  });
});

describe("OLE2 files", () => {
  const encrypted = compoundFile(["EncryptionInfo", "EncryptedPackage"]);
  const xls = compoundFile(["Workbook"]);

  const why = (bytes: Uint8Array, ...accept: ("spreadsheet" | "wordprocessing")[]): string => ((r) => (r.ok ? "opened" : r.refusal.reason))(openPackage(bytes, DEFAULT_LIMITS, accept));
  test("an encrypted file is refused as that, an old binary workbook as that, and to Word it is no archive", () => {
    expect([why(encrypted, "spreadsheet"), why(encrypted, "wordprocessing"), why(xls, "spreadsheet"), why(xls, "wordprocessing")]).toEqual(["encrypted", "encrypted", "binary_workbook", "zip_malformed"]);
  });

  test("a directory chain that loops or runs past the file ends, and names no encryption", () => {
    const looped = new Uint8Array(xls);
    new DataView(looped.buffer).setUint32(512 + 4, 1, true);
    const cut = encrypted.subarray(0, 1024 + 64);
    expect([why(looped, "spreadsheet"), why(cut, "spreadsheet")]).toEqual(["binary_workbook", "binary_workbook"]);
  });
});
