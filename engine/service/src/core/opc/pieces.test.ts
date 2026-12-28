// A long part packed in pieces: it unpacks to its bytes, and what was written before it changes nothing in them.
import { inflateRawSync } from "node:zlib";
import { expect, test } from "vitest";
import { deflated } from "./pieces.ts";

const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);

test("a part written after others is packed to the same bytes as one packed anew, and unpacks to its own", () => {
  const paragraphs = Array.from({ length: 30_000 }, (_, k) => `<w:p><w:r><w:t>Berth ${k} is let to boat ${(k * 7919) % 1009}.</w:t></w:r></w:p>`);
  let before: Uint8Array | null = null;
  for (const [at, words] of [[0, ""], [15_000, "A line put in."], [15_001, "Another, with more words in it."], [29_999, "The last."], [3, "The first."]] as const) {
    if (words !== "") paragraphs.splice(at, words.length % 2, `<w:p><w:r><w:t>${words}</w:t></w:r></w:p>`);
    const data = bytes(`<w:body>${paragraphs.join("")}</w:body>`);
    const packed = deflated(data, before);
    expect(Buffer.compare(inflateRawSync(packed), data)).toBe(0);
    expect(Buffer.compare(packed, deflated(new Uint8Array(data), null))).toBe(0);
    before = data;
  }
  for (const text of ["short", "x".repeat(2_000_000)]) expect(inflateRawSync(deflated(bytes(text), before)).toString()).toBe(text);
});
