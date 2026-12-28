// A sheet's part in pieces of rows is packed to the very bytes it is packed to whole, whatever was changed before.
import { inflateRawSync } from "node:zlib";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { joined, piecesOf, TextPiece, type Pieced } from "../xml/pieces.ts";
import { DEFAULT_LIMITS } from "./limits.ts";
import { openPackage, packagePart } from "./package.ts";
import { workbookFiles, zip } from "./packages.fixture.ts";
import { piecedData, wholeData } from "./part-data.ts";
import { replaceParts } from "./replace.ts";
import type { LazyXml } from "./xml-part.ts";

const UTF8 = { form: "utf-8", bom: false } as const;
/** Every row ends alike, every third is left out, and some hold signs of more than one byte. */
const row = (n: number, boat: string): string => `<row r="${n}"><c r="A${n}" t="str"><v>${boat}</v></c><c r="B${n}"><v>1</v></c></row>`;
const sheet = Array.from({ length: 30_000 }, (_, k) => (k % 3 === 2 ? "" : row(k + 1, `Berth ${k} — Zoë`))).join("");

test("a sheet packed by its pieces, changed or not, is packed as its whole text is, and unpacks to it", () => {
  const start = piecesOf(`<worksheet><sheetData>${sheet}</sheetData></worksheet>`);
  if (start === null) throw new Error("the sheet has no rows");
  let now: Pieced = start;
  for (const at of [null, 0, 7, 8, start.pieces.length - 1]) {
    if (at !== null) now = { ...now, pieces: now.pieces.map((p, k) => (k === at ? new TextPiece(p.text.replace("Zoë", "Årdal, longer than it was")) : p)) };
    const [pieced, whole] = [piecedData(now, UTF8), wholeData(new TextEncoder().encode(joined(now)))];
    const stream = Buffer.concat(pieced.packed.stretches);
    expect(stream.equals(Buffer.concat(whole.packed.stretches))).toBe(true);
    expect([pieced.length, pieced.packed.crc, pieced.packed.compressedSize]).toEqual([whole.length, whole.packed.crc, stream.length]);
    expect(inflateRawSync(stream).equals(whole.bytes)).toBe(true);
  }
});

test("a sheet that declares an encoding of few letters takes no other letter in a piece of its rows", () => {
  const part = "/xl/worksheets/sheet1.xml" as PartName;
  const files = { ...workbookFiles(), "xl/worksheets/sheet1.xml": `<?xml version="1.0" encoding="ISO-8859-1"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${row(1, "Wren")}</sheetData></worksheet>` };
  const opened = openPackage(zip(files), DEFAULT_LIMITS, ["spreadsheet"]);
  const pieced = opened.ok ? (packagePart(opened.doc, part)?.xml as LazyXml).pieced : null;
  if (!opened.ok || pieced === null) throw new Error("the workbook does not open");
  const put = (name: string): boolean => replaceParts(opened.doc, [{ part, pieced: { ...pieced, pieces: [new TextPiece(row(1, name))] } }]).ok;
  expect([put("Heron"), put("Wrén")]).toEqual([true, false]);
});
