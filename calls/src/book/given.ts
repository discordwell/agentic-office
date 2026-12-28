// What a caller gives as a value, as the save takes it, and the refusal of what cannot be read.
import { dateSerial } from "@agentic-office/service/core/sheet-ops";
import type { ValueInput } from "@agentic-office/types";

/** Why an edit cannot be read. */
export class Unread extends Error {
  readonly code: string;
  constructor(code: string, said: string) {
    super(said);
    this.code = code;
  }
}

/** A value as the save takes it. A string is words, whatever they look like. */
export function valueGiven(v: unknown, at: string): ValueInput {
  if (v === null || typeof v === "boolean") return v;
  if (typeof v === "string") return v === "" ? null : { text: v };
  if (typeof v === "number" && Number.isFinite(v)) return v;
  const { date, error } = (typeof v === "object" ? v : {}) as Partial<Record<"date" | "error", unknown>>;
  if (typeof date === "string") {
    const day = date.trim().replace(" ", "T");
    if (dateSerial(day, false) !== null) return { date: day };
    throw new Unread("date_unread", `"${date}" for ${at} is no day a workbook holds: write it as "2027-04-03" or "2027-04-03T14:30", with no time zone.`);
  }
  if (typeof error === "string") throw new Unread("value_unread", `An error, as ${error} for ${at}, is what a formula comes to and cannot be typed: write the formula, as =NA() for #N/A.`);
  const what = v instanceof Date ? `a Date: a day is { date: "${Number.isNaN(v.getTime()) ? "2027-04-03" : v.toISOString().slice(0, 10)}" }, which has no time zone` : `${typeof v === "number" ? String(v) : typeof v}: a value is a number, a string, true or false, null, or a day as { date: "2027-04-03" }`;
  throw new Unread("value_unread", `The value for ${at} is ${what}.`);
}
