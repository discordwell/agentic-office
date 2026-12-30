// Ids: text of one form at a boundary, and new ones in the order in which they were made.
import { expect, expectTypeOf, test } from "vitest";
import { z } from "zod";
import { type Clock, type Entropy, type Id, idSchema, newId } from "./index.ts";

const fileId = idSchema<"file">();
const at = (ms: number): Clock => ({ now: () => new Date(ms) });
const filled = (byte: number): Entropy => ({ bytes: (n) => new Uint8Array(n).fill(byte) });
const DAY = Date.UTC(2026, 10, 20);

test("an id at a boundary is a uuidv7 in either case, read in lower case as one of the schema's kind, and what is wrong with another is said", () => {
  const text = "0193a1b2-c3d4-7e5f-8a6b-7c8d9e0f1a2b";
  expectTypeOf(z.parse(fileId, text)).toEqualTypeOf<Id<"file">>();
  expectTypeOf(z.object({ id: fileId }).parse({ id: text }).id).toEqualTypeOf<Id<"file">>();
  // RFC 9562 section 4: hexadecimal digits are case-insensitive on input.
  expect([z.parse(fileId, text), z.parse(fileId, text.toUpperCase())]).toEqual([text, text]);
  for (const bad of ["0193a1b2c3d47e5f8a6b7c8d9e0f1a2b", "", 42]) expect(z.safeParse(fileId, bad).success).toBe(false);
  const message = (value: string): string | undefined => z.safeParse(fileId, value).error?.issues[0]?.message;
  expect(message("0193a1b2-c3d4-4e5f-8a6b-7c8d9e0f1a2b")).toBe("This uuid is version 4. Write a uuidv7.");
  expect(message("0193a1b2-c3d4-7e5f-ca6b-7c8d9e0f1a2b")).toBe("This uuid's variant is not RFC 9562's. Write a uuidv7.");
  expect(message("0193a1b2")).toBe("Write a uuid as 8-4-4-4-12 hexadecimal digits.");
});

test("a new id is a uuidv7 of the clock's millisecond and the entropy, which the schema accepts", () => {
  const clock = at(Date.UTC(2026, 10, 20, 15, 4, 5, 6));
  expectTypeOf(newId<"file">(clock, filled(0xff))).toEqualTypeOf<Id<"file">>();
  // RFC 9562 section 5.7: 48 bits of Unix milliseconds, version 7, variant 10.
  expect([0xff, 0].map((byte) => z.parse(fileId, newId<"file">(clock, filled(byte))))).toEqual(["01a1f97c-728e-7fff-bfff-ffffffffffff", "01a1f97c-728e-7000-8000-000000000000"]);
  expect(() => newId(at(-1), filled(0))).toThrow(RangeError);
});

test("each id is after the one it is given, in one millisecond, when the clock goes back, and when the last one's random bits are spent", () => {
  let state = 7;
  const entropy: Entropy = { bytes: (n) => Uint8Array.from({ length: n }, () => (state = (state * 75 + 74) % 65_537) % 256) };
  const ids: Id<"event">[] = [];
  // The clock stands still, then steps back a second.
  for (let i = 0; i < 1000; i++) ids.push(newId<"event">(at(i < 500 ? DAY : DAY - 1000), entropy, ids.at(-1)));
  expect(ids).toEqual(ids.toSorted());
  expect(new Set(ids).size).toBe(1000);
  // Without the last id, ids of one millisecond fall in random order.
  const unordered = Array.from({ length: 50 }, () => newId<"event">(at(DAY), entropy));
  expect(unordered).not.toEqual(unordered.toSorted());
  const next = newId(at(DAY), filled(0), newId<"event">(at(DAY), filled(0xff)));
  expect(parseInt(next.replace(/-/g, "").slice(0, 12), 16)).toBe(DAY + 1);
});
