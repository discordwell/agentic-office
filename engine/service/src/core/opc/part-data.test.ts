// A sheet's part in pieces of rows is packed to the very bytes it is packed to whole, whatever was changed before.
import { inflateRawSync } from "node:zlib";
import { expect, test } from "vitest";
import { joined, piecesOf, TextPiece, type Pieced } from "../xml/pieces.ts";
import { piecedData, wholeData } from "./part-data.ts";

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
