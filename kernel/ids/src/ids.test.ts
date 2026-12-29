// Ids: text of one form at a boundary, and new ones in the order in which they were made.
import { describe, expect, expectTypeOf, it } from "vitest";
import { z } from "zod";
import { type Clock, type Entropy, type Id, idSchema, newId } from "./index.ts";

describe("an id at a boundary and a new id", () => {
  const fileId = idSchema<"file">();
  const text = "0193a1b2-c3d4-7e5f-8a6b-7c8d9e0f1a2b";
  const message = (value: unknown): string | undefined =>
    z.safeParse(fileId, value).error?.issues[0]?.message;

  it("parses a uuidv7 in either case into a lower-case Id of the schema's kind, and nothing else", () => {
    expectTypeOf(z.parse(fileId, text)).toEqualTypeOf<Id<"file">>();
    expectTypeOf(z.object({ id: fileId }).parse({ id: text }).id).toEqualTypeOf<Id<"file">>();
    expect(z.parse(fileId, text)).toBe(text);
    // RFC 9562 section 4: hexadecimal digits are case-insensitive on input.
    expect(z.parse(fileId, text.toUpperCase())).toBe(text);
    for (const bad of ["0193a1b2c3d47e5f8a6b7c8d9e0f1a2b", "", 42]) {
      expect(z.safeParse(fileId, bad).success).toBe(false);
    }
  });

  it("says what is wrong with a uuid that is not a uuidv7", () => {
    expect(message("0193a1b2-c3d4-4e5f-8a6b-7c8d9e0f1a2b")).toBe(
      "This uuid is version 4. Write a uuidv7.",
    );
    expect(message("0193a1b2-c3d4-7e5f-ca6b-7c8d9e0f1a2b")).toBe(
      "This uuid's variant is not RFC 9562's. Write a uuidv7.",
    );
    expect(message("0193a1b2")).toBe("Write a uuid as 8-4-4-4-12 hexadecimal digits.");
  });

  it("mints a uuidv7 from the clock's millisecond and the entropy, which the schema accepts", () => {
    const clock: Clock = { now: () => new Date(Date.UTC(2026, 10, 20, 15, 4, 5, 6)) };
    const entropy: Entropy = { bytes: (n) => new Uint8Array(n).fill(0xff) };
    const id = newId<"file">(clock, entropy);
    expectTypeOf(id).toEqualTypeOf<Id<"file">>();
    expect(z.parse(fileId, id)).toBe(id);
    // RFC 9562 section 5.7: 48 bits of Unix milliseconds, version 7, variant 10.
    expect(parseInt(id.replace(/-/g, "").slice(0, 12), 16)).toBe(clock.now().getTime());
    expect(id).toBe("01a1f97c-728e-7fff-bfff-ffffffffffff");
    const zeros: Entropy = { bytes: (n) => new Uint8Array(n) };
    expect(newId(clock, zeros)).toBe("01a1f97c-728e-7000-8000-000000000000");
    expect(() => newId({ now: () => new Date(-1) }, zeros)).toThrow(RangeError);
  });

  it("mints each id after the one it is given, in one millisecond and when the clock goes back", () => {
    let state = 7;
    const entropy: Entropy = {
      bytes: (n) =>
        Uint8Array.from({ length: n }, () => (state = (state * 75 + 74) % 65_537) % 256),
    };
    const ms = Date.UTC(2026, 10, 20);
    const ids: Id<"event">[] = [];
    let last: Id<"event"> | undefined;
    for (let i = 0; i < 1000; i++) {
      // The clock stands still, then steps back a second.
      const at = i < 500 ? ms : ms - 1000;
      last = newId<"event">({ now: () => new Date(at) }, entropy, last);
      ids.push(last);
    }
    expect(ids).toEqual(ids.toSorted());
    expect(new Set(ids).size).toBe(1000);
    for (const id of ids) expect(z.parse(idSchema<"event">(), id)).toBe(id);
    // Without the last id, ids of one millisecond fall in random order.
    const unordered = Array.from({ length: 50 }, () =>
      newId<"event">({ now: () => new Date(ms) }, entropy),
    );
    expect(unordered).not.toEqual(unordered.toSorted());
  });

  it("moves to the next millisecond when the last id's random bits are spent", () => {
    const clock: Clock = { now: () => new Date(Date.UTC(2026, 10, 20)) };
    const full = newId<"event">(clock, { bytes: (n) => new Uint8Array(n).fill(0xff) });
    const next = newId(clock, { bytes: (n) => new Uint8Array(n) }, full);
    expect(next > full).toBe(true);
    expect(parseInt(next.replace(/-/g, "").slice(0, 12), 16)).toBe(clock.now().getTime() + 1);
  });
});
