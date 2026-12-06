// The ids every package shares.
import { z } from "zod";

declare const brand: unique symbol;
export type Brand<T, B extends string> = T & { readonly [brand]: B };

export type Sha256 = Brand<string, "Sha256">;
export type TurnId = Brand<string, "TurnId">;
/** Minted by the client that sends the call. */
export type CallId = Brand<string, "CallId">;

/** The actor of the tool contract: who a call or a change is attributed to. */
export interface ToolActor {
  /** The user the session acts for, or the person who wrote. */
  readonly principal: string;
  readonly kind: "agent" | "person";
  readonly author: string;
}

/** Crypto in production, seeded in tests. */
export interface Entropy {
  bytes(n: number): Uint8Array;
}

export interface Clock {
  now(): Date;
}

declare const opaque: unique symbol;
/**
 * A value a caller holds and passes on but cannot construct, read, or pass as Json. Its owning module gives it a shape.
 * An interface, so it takes no implicit index signature and is not a Json object.
 */
export interface Opaque<B extends string> {
  readonly [opaque]: B;
}

declare const idKind: unique symbol;
/**
 * A uuidv7 in canonical text form. A string from outside is parsed into one by idSchema at the boundary, never
 * cast, and newId makes a new one. Its own symbol, so no Brand passes as an Id.
 */
export type Id<K extends string> = string & { readonly [idKind]: K };

export type TenantId = Id<"tenant">;
export type RunId = Id<"run">;
export type SessionId = Id<"session">;
export type EventId = Id<"event">;
export type DecisionId = Id<"decision">;
export type ScheduleId = Id<"schedule">;

const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/**
 * Parses an Id of kind K at a boundary, the only place text becomes an Id: a uuidv7's 8-4-4-4-12 text in either case,
 * which RFC 9562 section 4 reads alike, held in lower case. Zod's core type, as every shared schema is: parse with
 * z.parse(idSchema<"file">(), text), not a method on the schema.
 */
export function idSchema<K extends string>(): z.core.$ZodType<Id<K>, string> {
  return z
    .string()
    .regex(UUID, "Write a uuid as 8-4-4-4-12 hexadecimal digits.")
    .transform((text, ctx) => {
      const id = text.toLowerCase();
      // RFC 9562 section 5.7: the version digit is 7 and the variant's first two bits are 10.
      const wrong =
        id[14] !== "7"
          ? `This uuid is version ${id[14]}. Write a uuidv7.`
          : "89ab".includes(id[19] ?? "")
            ? undefined
            : "This uuid's variant is not RFC 9562's. Write a uuidv7.";
      if (wrong === undefined) return id as Id<K>;
      ctx.issues.push({ code: "custom", message: wrong, input: text });
      return z.NEVER;
    });
}

const RANDOM_BITS = 74n;

/**
 * A new uuidv7 (RFC 9562 section 5.7) from the clock's millisecond and ten bytes of the entropy. The caller passes
 * the Entropy, so this package draws no randomness itself; a test passes a seeded one. Ids of one millisecond fall in
 * random order. A caller that keeps them in the order it made them passes the last as after: the new id is then
 * greater (RFC 9562 section 6.2, method 2), even when the clock stood still or went back.
 */
export function newId<K extends string>(clock: Clock, entropy: Entropy, after?: Id<K>): Id<K> {
  const ms = clock.now().getTime();
  if (!Number.isInteger(ms) || ms < 0 || ms >= 2 ** 48) {
    throw new RangeError(`${ms} is not a uuidv7 time: give milliseconds from 1970 to 10889.`);
  }
  let time = BigInt(ms);
  let random: bigint | undefined;
  if (after !== undefined) {
    const last = BigInt(`0x${after.replace(/-/g, "")}`);
    const lastTime = last >> 80n;
    // rand_a is the 12 bits after the version, rand_b the 62 after the variant: one 74-bit counter.
    const lastRandom = (((last >> 64n) & 0xfffn) << 62n) | (last & ((1n << 62n) - 1n));
    if (lastTime >= time && lastRandom + 1n < 1n << RANDOM_BITS) {
      time = lastTime;
      random = lastRandom + 1n;
    } else if (lastTime >= time) {
      time = lastTime + 1n;
    }
  }
  if (random === undefined) {
    const bytes = entropy.bytes(10);
    let low = BigInt((bytes[2] ?? 0) & 0x3f);
    for (let i = 3; i < 10; i++) low = (low << 8n) | BigInt(bytes[i] ?? 0);
    random = (BigInt((((bytes[0] ?? 0) & 0x0f) << 8) | (bytes[1] ?? 0)) << 62n) | low;
  }
  const value =
    (time << 80n) |
    (0x7n << 76n) |
    ((random >> 62n) << 64n) |
    (0b10n << 62n) |
    (random & ((1n << 62n) - 1n));
  const hex = value.toString(16).padStart(32, "0");
  const text = `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
  return text as Id<K>;
}
