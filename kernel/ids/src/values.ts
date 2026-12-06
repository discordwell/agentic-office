// The TypeScript forms of the column values every row and event body uses. kernel/tools re-exports IsoDate,
// JsonPointer, and JsonSchema from here, so each has one declaration.
//
// Each has one constructor, one schema that parses it at a boundary, and readers. At run time each is its canonical
// text, the form its schema parses, so JSON.stringify of a body and its schema round-trip. Only this file turns text
// into one. The schemas are zod's core type: parse with z.parse(InstantSchema, text) and compose with
// z.optional(InstantSchema).

import { z } from "zod";
import type { Opaque } from "./ids.ts";

/** A timestamptz: an instant to the microsecond, Postgres' precision. */
export type Instant = Opaque<"Instant">;

const INSTANT =
  /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,6}))?(?:Z|([+-])(\d{2}):(\d{2}))$/;
const FIRST_MS = new Date(0).setUTCFullYear(1, 0, 1);
const END_MS = new Date(0).setUTCFullYear(10_000, 0, 1);

/** Microseconds since the epoch of an instant's text, or undefined when the text is not one. */
function instantMicros(text: string): bigint | undefined {
  const m = INSTANT.exec(text);
  if (m === null) return undefined;
  const [year = 0, month = 0, day = 0, hour = 0, minute = 0, second = 0] = m
    .slice(1, 7)
    .map(Number);
  const date = new Date(new Date(0).setUTCFullYear(year, month - 1, day));
  if (year < 1 || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return undefined;
  if (hour > 23 || minute > 59 || second > 59) return undefined;
  const [sign, offsetHours, offsetMinutes] = [m[8], Number(m[9]), Number(m[10])];
  if (sign !== undefined && (offsetHours > 15 || offsetMinutes > 59)) return undefined;
  const offset =
    sign === undefined ? 0 : (sign === "-" ? -1 : 1) * (offsetHours * 60 + offsetMinutes);
  const ms = date.setUTCHours(hour, minute - offset, second, 0);
  if (ms < FIRST_MS || ms >= END_MS) return undefined;
  return BigInt(ms) * 1000n + BigInt((m[7] ?? "").padEnd(6, "0"));
}

/** The canonical text: Date.toISOString's, with three more digits when the instant has microseconds. */
function instantText(micros: bigint): Instant {
  const ms = micros / 1000n - (micros % 1000n < 0n ? 1n : 0n);
  const iso = new Date(Number(ms)).toISOString();
  const us = micros - ms * 1000n;
  return `${iso.slice(0, 23)}${us === 0n ? "" : String(us).padStart(3, "0")}Z` as unknown as Instant;
}

/** The Instant of a Date, such as Clock.now(). An invalid Date, or one outside UTC years 0001 to 9999, throws a RangeError. */
export function instantOf(date: Date): Instant {
  const ms = date.getTime();
  if (!(ms >= FIRST_MS && ms < END_MS)) {
    throw new RangeError(`${String(date)} is not an instant in UTC years 0001 to 9999.`);
  }
  return instantText(BigInt(ms) * 1000n);
}

/** Parses an Instant at a boundary, such as "2026-11-20T15:04:05Z" or "2026-11-20T10:04:05.123456-05:00". */
export const InstantSchema: z.core.$ZodType<Instant, string> = z.string().transform((text, ctx) => {
  const micros = instantMicros(text);
  if (micros !== undefined) return instantText(micros);
  ctx.issues.push({
    code: "custom",
    message:
      'Write a timestamp with seconds and "Z" or an offset, as "2026-11-20T10:04:05.123456-05:00": at most six ' +
      "fraction digits, an offset to 15:59, in UTC years 0001 to 9999.",
    input: text,
  });
  return z.NEVER;
});

/** Whole milliseconds since the Unix epoch, for comparison and arithmetic. Microseconds are dropped, as a Date drops them. */
export function instantMs(instant: Instant): number {
  const micros = instantMicros(formatInstant(instant)) ?? 0n;
  return Number(micros / 1000n - (micros % 1000n < 0n ? 1n : 0n));
}

/** The canonical UTC text, "2026-11-20T15:04:05.000Z" or "2026-11-20T15:04:05.123456Z", which a Json body or a column holds. */
export function formatInstant(instant: Instant): string {
  return instant as unknown as string;
}

/** An interval of fixed length to the millisecond, negative for an offset before its anchor. */
export type Duration = Opaque<"Duration">;

// Only the last part may have a fraction (ISO 8601).
const UNIT_MS = [604_800_000n, 86_400_000n, 3_600_000n, 60_000n, 1000n] as const;
const DURATION =
  /^(-)?P(?!$)(?:(\d+(?:\.\d+)?)W)?(?:(\d+(?:\.\d+)?)D)?(?:T(?=\d)(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?$/;

/** The signed milliseconds of ISO 8601 text, a fraction of a millisecond rounded half away from zero, or undefined. */
function durationMillis(text: string): bigint | undefined {
  const m = DURATION.exec(text);
  if (m === null) return undefined;
  const parts = m.slice(2, 7);
  const last = parts.findLastIndex((part) => part !== undefined);
  let size = 0n;
  for (const [i, part] of parts.entries()) {
    if (part === undefined) continue;
    const [whole = "0", fraction = ""] = part.split(".");
    if (fraction !== "" && i !== last) return undefined;
    const scale = 10n ** BigInt(fraction.length);
    size += (BigInt(whole + fraction) * (UNIT_MS[i] ?? 0n) * 2n + scale) / (2n * scale);
  }
  return m[1] === undefined ? size : -size;
}

/** A Duration of whole milliseconds, negative for an offset before its anchor. Anything else throws a RangeError. */
export function durationOf(ms: number): Duration {
  if (!Number.isSafeInteger(ms)) {
    throw new RangeError(`${ms} is not a duration: give whole milliseconds.`);
  }
  const size = Math.abs(ms);
  const days = Math.floor(size / 86_400_000);
  const hours = Math.floor((size % 86_400_000) / 3_600_000);
  const minutes = Math.floor((size % 3_600_000) / 60_000);
  const seconds = Math.floor((size % 60_000) / 1000);
  const millis = size % 1000;
  const fraction = millis === 0 ? "" : `.${String(millis).padStart(3, "0").replace(/0+$/, "")}`;
  const second = seconds === 0 && millis === 0 ? "" : `${seconds}${fraction}S`;
  const time = `${hours ? `${hours}H` : ""}${minutes ? `${minutes}M` : ""}${second}`;
  const text =
    size === 0 ? "PT0S" : `${ms < 0 ? "-" : ""}P${days ? `${days}D` : ""}${time ? `T${time}` : ""}`;
  return text as unknown as Duration;
}

/** Parses a Duration at a boundary: ISO 8601 with weeks, days, hours, minutes, and seconds, such as "PT72H" or "-PT30M". */
export const DurationSchema: z.core.$ZodType<Duration, string> = z
  .string()
  .transform((text, ctx) => {
    const ms = durationMillis(text);
    if (
      ms !== undefined &&
      ms <= BigInt(Number.MAX_SAFE_INTEGER) &&
      -ms <= BigInt(Number.MAX_SAFE_INTEGER)
    ) {
      return durationOf(Number(ms));
    }
    ctx.issues.push({
      code: "custom",
      message:
        ms === undefined
          ? 'Write an ISO 8601 duration with weeks, days, hours, minutes, or seconds, as "PT72H"; only the last part takes a fraction.'
          : `"${text}" is longer than a duration holds: at most ${Number.MAX_SAFE_INTEGER} milliseconds.`,
      input: text,
    });
    return z.NEVER;
  });

/** The length in whole milliseconds. */
export function durationMs(duration: Duration): number {
  return Number(durationMillis(formatDuration(duration)) ?? 0n);
}

/** The canonical ISO 8601 text, such as "P3D" or "PT1M30.5S", which a Json body or a column holds. */
export function formatDuration(duration: Duration): string {
  return duration as unknown as string;
}

/** A date, "2026-11-20". */
export type IsoDate = string;

/** A jsonb value: the JSON grammar of RFC 8259, which is what Postgres stores. */
export type Json =
  | null
  | boolean
  | number
  | string
  | readonly Json[]
  | { readonly [key: string]: Json };
/** RFC 6901: "" is the whole document, and every other pointer starts with "/". */
export type JsonPointer = "" | `/${string}`;
/** A JSON Schema document held as Json, so a row or an event body stores one as it is. */
export type JsonSchema = { readonly [keyword: string]: Json };
