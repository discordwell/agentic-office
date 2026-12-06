// The shared ids and values keep the guarantees callers rely on. tsc checks the assertions, so a removed or reshaped
// declaration fails the type check.
import { describe, expect, expectTypeOf, it } from "vitest";
import { z } from "zod";
import {
  type Brand,
  type CallId,
  type Clock,
  type DecisionId,
  type Duration,
  DurationSchema,
  durationMs,
  durationOf,
  type Entropy,
  type EventId,
  formatDuration,
  formatInstant,
  type Id,
  idSchema,
  type Instant,
  InstantSchema,
  instantMs,
  instantOf,
  type IsoDate,
  type Json,
  type JsonPointer,
  type JsonSchema,
  newId,
  type Opaque,
  type RunId,
  type ScheduleId,
  type SessionId,
  type Sha256,
  type TenantId,
  type ToolActor,
  type TurnId,
} from "./index.ts";

describe("ids", () => {
  it("an id of one kind is not an id of another, and a plain string is neither", () => {
    expectTypeOf<TenantId>().toEqualTypeOf<Id<"tenant">>();
    expectTypeOf<RunId>().not.toEqualTypeOf<TenantId>();
    expectTypeOf<EventId>().toExtend<string>();
    expectTypeOf<string>().not.toExtend<EventId>();
    expectTypeOf<EventId>().not.toExtend<RunId>();
    expectTypeOf<string>().not.toExtend<DecisionId>();
    expectTypeOf<ScheduleId>().not.toExtend<RunId>();
    expectTypeOf<SessionId>().toEqualTypeOf<Id<"session">>();
  });

  it("a brand and an id never pass for each other, even under one name", () => {
    expectTypeOf<Brand<string, "tenant">>().not.toExtend<TenantId>();
    expectTypeOf<Id<"Sha256">>().not.toExtend<Sha256>();
    expectTypeOf<TurnId>().not.toExtend<Id<string>>();
  });

  it("every id is an id of some kind, so a resource id can hold any of them", () => {
    expectTypeOf<TenantId>().toExtend<Id<string>>();
    expectTypeOf<Id<"project">>().toExtend<Id<string>>();
  });

  it("the tool contract's ids are text of their own brand", () => {
    expectTypeOf<Sha256>().toExtend<string>();
    expectTypeOf<string>().not.toExtend<Sha256>();
    expectTypeOf<TurnId>().not.toExtend<CallId>();
    expectTypeOf<CallId>().not.toExtend<TurnId>();
    expectTypeOf<SessionId>().not.toExtend<TurnId>();
  });

  it("a tool actor is an agent or a person, and carries the name its changes are written under", () => {
    expectTypeOf<ToolActor>().toEqualTypeOf<{
      readonly principal: string;
      readonly kind: "agent" | "person";
      readonly author: string;
    }>();
  });

  it("randomness and time come through ports a test can seed", () => {
    expectTypeOf<Entropy>().toEqualTypeOf<{ bytes(n: number): Uint8Array }>();
    expectTypeOf<Clock>().toEqualTypeOf<{ now(): Date }>();
  });
});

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

describe("Instant", () => {
  const at = new Date(Date.UTC(2026, 10, 20, 15, 4, 5, 6));

  it("is made from a Date and read back as the same millisecond and canonical UTC text", () => {
    const instant: Instant = instantOf(at);
    expect(instantMs(instant)).toBe(at.getTime());
    expect(formatInstant(instant)).toBe("2026-11-20T15:04:05.006Z");
    expect(formatInstant(instantOf(new Date(Date.UTC(2026, 10, 20, 15, 4, 5))))).toBe(
      "2026-11-20T15:04:05.000Z",
    );
  });

  it("parses the text the predicate reads as a timestamp, to the microsecond, into canonical UTC text", () => {
    const parsed: Instant = z.parse(InstantSchema, "2026-11-20T10:04:05.006-05:00");
    expect(parsed).toBe(instantOf(at));
    const cases: readonly [string, string][] = [
      ["2026-11-20T15:04:05Z", "2026-11-20T15:04:05.000Z"],
      ["2026-11-20T15:04:05.123456+00:00", "2026-11-20T15:04:05.123456Z"],
      ["2026-11-20T15:04:05.9999Z", "2026-11-20T15:04:05.999900Z"],
      ["0001-01-01T15:00:00.25+15:00", "0001-01-01T00:00:00.250Z"],
      ["9999-12-31T23:59:59.999999Z", "9999-12-31T23:59:59.999999Z"],
      ["1969-12-31T23:59:59.999999Z", "1969-12-31T23:59:59.999999Z"],
    ];
    for (const [text, canonical] of cases) {
      expect(formatInstant(z.parse(InstantSchema, text))).toBe(canonical);
    }
    expect(instantMs(z.parse(InstantSchema, "1969-12-31T23:59:59.999999Z"))).toBe(-1);
  });

  it("refuses text the predicate refuses, and a Date outside its years", () => {
    for (const bad of [
      "2026-11-20T15:04:05",
      "2026-11-20 15:04:05.123456+00",
      "2026-11-20T15:04Z",
      "2026-11-20T15:04:05.1234567Z",
      "2026-02-30T09:30:00Z",
      "2026-11-20T24:00:00Z",
      "2026-11-20T15:04:05+16:00",
      "9999-12-31T23:59:59-01:00",
      "yesterday",
    ]) {
      expect(z.safeParse(InstantSchema, bad).success).toBe(false);
    }
    expect(() => instantOf(new Date(Number.NaN))).toThrow(RangeError);
    expect(() => instantOf(new Date(Date.UTC(10_000, 0, 1)))).toThrow(RangeError);
  });

  it("refuses a written year 0000, as Postgres and the predicate do, even when its offset lands in year 0001", () => {
    for (const bad of [
      "0000-12-31T23:59:59-00:01",
      "0000-12-31T23:30:00-15:59",
      "0000-06-01T00:00:00Z",
    ]) {
      expect(z.safeParse(InstantSchema, bad).success).toBe(false);
    }
    expect(formatInstant(z.parse(InstantSchema, "0001-01-01T00:00:00Z"))).toBe(
      "0001-01-01T00:00:00.000Z",
    );
  });

  it("round-trips through JSON text and its schema", () => {
    const precise = z.parse(InstantSchema, "2026-11-20T15:04:05.123456Z");
    for (const instant of [instantOf(at), precise]) {
      const body = JSON.parse(JSON.stringify({ at: instant })) as { at: string };
      expect(z.parse(InstantSchema, body.at)).toBe(instant);
    }
  });
});

describe("Duration", () => {
  it("is made from whole milliseconds, negative before an anchor, and read back as milliseconds and canonical ISO 8601 text", () => {
    const cases: readonly [number, string][] = [
      [0, "PT0S"],
      [1500, "PT1.5S"],
      [90_000, "PT1M30S"],
      [259_200_000, "P3D"],
      [93_784_005, "P1DT2H3M4.005S"],
      [-1_800_000, "-PT30M"],
    ];
    for (const [ms, text] of cases) {
      const duration: Duration = durationOf(ms);
      expect(durationMs(duration)).toBe(ms);
      expect(formatDuration(duration)).toBe(text);
    }
    for (const bad of [1.5, -0.5, Number.NaN, Number.POSITIVE_INFINITY]) {
      expect(() => durationOf(bad)).toThrow(RangeError);
    }
  });

  it("reads back every millisecond it was made from, exactly", () => {
    for (let ms = -120_000; ms <= 120_000; ms += 7) {
      expect(durationMs(durationOf(ms))).toBe(ms);
    }
    expect(durationMs(durationOf(-32_767))).toBe(-32_767);
  });

  it("parses ISO 8601 with fixed units at a boundary into the same duration as its milliseconds", () => {
    expect(z.parse(DurationSchema, "PT72H")).toBe(durationOf(259_200_000));
    expect(z.parse(DurationSchema, "P1W")).toBe(durationOf(604_800_000));
    expect(z.parse(DurationSchema, "PT0.0004S")).toBe(durationOf(0));
    expect(z.parse(DurationSchema, "PT0.0006S")).toBe(durationOf(1));
    expect(z.parse(DurationSchema, "-PT0.5H")).toBe(durationOf(-1_800_000));
    expect(z.parse(DurationSchema, "P1DT1.5H")).toBe(durationOf(91_800_000));
    for (const bad of [
      "P",
      "PT",
      "-P",
      "P1DT",
      "P1M",
      "P1Y",
      "72h",
      "+PT1S",
      "--PT1S",
      "",
      "P1.5DT2H",
    ]) {
      expect(z.safeParse(DurationSchema, bad).success).toBe(false);
    }
  });

  it("refuses a duration too long to hold as a validation issue, not a throw", () => {
    const parsed = z.safeParse(DurationSchema, "P99999999999999D");
    expect(parsed.success).toBe(false);
  });
});

describe("opaque values", () => {
  it("cannot be built from a literal, a brand, or an id of the same name", () => {
    expectTypeOf<string>().not.toExtend<Instant>();
    expectTypeOf<Date>().not.toExtend<Instant>();
    expectTypeOf<number>().not.toExtend<Duration>();
    expectTypeOf<Brand<unknown, "Instant">>().not.toExtend<Instant>();
    expectTypeOf<Id<"Instant">>().not.toExtend<Instant>();
  });

  it("are not each other", () => {
    expectTypeOf<Instant>().not.toExtend<Duration>();
    expectTypeOf<Duration>().not.toExtend<Opaque<"Instant">>();
  });

  it("have no field a caller can read and do not pass as Json", () => {
    expectTypeOf<keyof Instant>().not.toExtend<string>();
    expectTypeOf<Instant>().not.toExtend<Json>();
    expectTypeOf<Duration>().not.toExtend<JsonSchema>();
  });
});

describe("values", () => {
  it("a date is ISO text", () => {
    expectTypeOf<"2026-11-20">().toExtend<IsoDate>();
    expectTypeOf<IsoDate>().toExtend<string>();
    expectTypeOf<number>().not.toExtend<IsoDate>();
  });

  it("Json holds nested JSON and nothing JSON cannot carry", () => {
    expectTypeOf<{ a: [1, "b", null, { c: true }] }>().toExtend<Json>();
    expectTypeOf<TenantId>().toExtend<Json>();
    expectTypeOf<undefined>().not.toExtend<Json>();
    expectTypeOf<() => void>().not.toExtend<Json>();
    expectTypeOf<{ a: bigint }>().not.toExtend<Json>();
  });

  it("a JSON pointer is empty or starts with a slash", () => {
    expectTypeOf<"">().toExtend<JsonPointer>();
    expectTypeOf<"/a/0">().toExtend<JsonPointer>();
    expectTypeOf<"a/0">().not.toExtend<JsonPointer>();
  });

  it("a JSON Schema document is an object of any members", () => {
    expectTypeOf<{
      type: "object";
      properties: { a: { type: "string" } };
    }>().toExtend<JsonSchema>();
    expectTypeOf<"object">().not.toExtend<JsonSchema>();
  });

  it("a JSON Schema document is Json, so a row or an event body holds one as it is", () => {
    expectTypeOf<JsonSchema>().toExtend<Json>();
    expectTypeOf<{ type: "object"; default: bigint }>().not.toExtend<JsonSchema>();
  });
});
