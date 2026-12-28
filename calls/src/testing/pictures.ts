// Small picture files for the tests, of one colour, and what of a Word file's media the tests read back.
import { crc32, deflateSync } from "node:zlib";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";

const chunk = (kind: string, data: Uint8Array): Buffer => {
  const body = Buffer.concat([Buffer.from(kind, "latin1"), data]);
  const [size, sum] = [Buffer.alloc(4), Buffer.alloc(4)];
  size.writeUInt32BE(data.length);
  sum.writeUInt32BE(crc32(body));
  return Buffer.concat([size, body, sum]);
};

/** A grey PNG of this many pixels; `shade` sets two of one size apart. */
export function png(w: number, h: number, shade = 128): Uint8Array {
  const head = Buffer.alloc(13);
  head.writeUInt32BE(w, 0);
  head.writeUInt32BE(h, 4);
  head.set([8, 0, 0, 0, 0], 8);
  const rows = Buffer.alloc((w + 1) * h, shade).map((x, i) => (i % (w + 1) === 0 ? 0 : x));
  const signature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  return new Uint8Array(Buffer.concat([signature, chunk("IHDR", head), chunk("IDAT", deflateSync(rows)), chunk("IEND", Buffer.alloc(0))]));
}

/** A TIFF of one colour with its samples as they are, at 144 dots to an inch; grey, or in the four inks of print. */
export function tiff(w: number, h: number, inks = false): Uint8Array {
  const tags: readonly (readonly [number, number, number])[] = [
    [256, 4, w], [257, 4, h], [258, 3, 8], [259, 3, 1], [262, 3, inks ? 5 : 1], [273, 4, 200], [277, 3, inks ? 4 : 1], [278, 4, h], [279, 4, w * h * (inks ? 4 : 1)], [282, 5, 184], [283, 5, 184], [296, 3, 2],
  ];
  const b = Buffer.alloc(200 + w * h * (inks ? 4 : 1), 90);
  b.write("II*\0", 0, "latin1");
  b.writeUInt32LE(8, 4);
  b.writeUInt16LE(tags.length, 8);
  tags.forEach(([tag, type, value], i) => {
    b.writeUInt16LE(tag, 10 + i * 12);
    b.writeUInt16LE(type, 12 + i * 12);
    b.writeUInt32LE(1, 14 + i * 12);
    b.writeUInt32LE(value, 18 + i * 12);
  });
  b.writeUInt32LE(0, 10 + tags.length * 12);
  b.writeUInt32LE(144, 184);
  b.writeUInt32LE(1, 188);
  return new Uint8Array(b);
}

/** What the file's media parts hold, by their names. */
export function media(file: Uint8Array): ReadonlyMap<string, Uint8Array> {
  const read = openPackage(file, DEFAULT_LIMITS);
  if (!read.ok) throw new Error(read.refusal.detail);
  return new Map(
    packageParts(read.doc).flatMap((p) => {
      const bytes = p.name.startsWith("/word/media/") ? partBytes(read.doc, p.name) : undefined;
      return bytes?.ok === true ? [[p.name, bytes.bytes] as const] : [];
    }),
  );
}
