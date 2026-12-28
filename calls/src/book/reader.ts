// Whose Excel a workbook is read and worked out for: the country, by whose habits words are read and values shown, and
// the day and time it is there.
import { AMERICAN_HABITS, type Habits, type WorkbookModel } from "@agentic-office/service/core/sml";
import { regionFor, type Region } from "@agentic-office/service/core/calc";
import type { Refusal } from "../types.ts";

export interface Asked {
  readonly country?: string | undefined;
  readonly now?: Date | undefined;
  readonly timeZone?: string | undefined;
}
export interface Reader {
  readonly country: string | null;
  /** Null for the United States. */
  readonly region: Region | null;
  readonly habits: Habits;
  /** The day and time there, as Excel counts them from 1900. */
  readonly now: number;
  readonly year: number;
}

const DAY_MS = 86_400_000;
/** Days from 1900 to 1904, where some workbooks begin to count. */
const TO_1904 = 1462;

/** The day and time there, as a workbook counts its days. */
export const nowIn = (model: WorkbookModel, { now }: Reader): number => (model.date1904 ? now - TO_1904 : now);

/** What a clock on the wall shows at `now` in a time zone, that of the process where none is named. */
function wallClock(now: Date, timeZone: string | undefined): number {
  const format = new Intl.DateTimeFormat("en-US", {
    ...(timeZone === undefined ? {} : { timeZone }),
    calendar: "gregory",
    numberingSystem: "latn",
    hourCycle: "h23",
    year: "numeric",
    month: "numeric",
    day: "numeric",
    hour: "numeric",
    minute: "numeric",
    second: "numeric",
  });
  const part = Object.fromEntries(format.formatToParts(now).map((p) => [p.type, Number(p.value)]));
  const { year = 0, month = 1, day = 1, hour = 0, minute = 0, second = 0 } = part;
  return Date.UTC(year, month - 1, day, hour, minute, second);
}

export function readerOf({ country, now = new Date(), timeZone }: Asked): Reader | Refusal {
  const refuse = (code: string, said: string): Refusal => ({ edit: null, code, said });
  if (country !== undefined && typeof country !== "string") return refuse("country_unknown", '`country` is the two letters of a country, as "DE".');
  if (!(now instanceof Date) || Number.isNaN(now.getTime())) return refuse("date_unread", "`now` is a Date.");
  const region = country === undefined ? null : regionFor(country);
  if (region === undefined) return refuse("country_unknown", `"${country}" is no country: give its two letters, as "DE", or one of its languages, as "fr-CH".`);
  let wall: number;
  try {
    wall = wallClock(now, timeZone);
  } catch {
    return refuse("time_zone_unknown", `"${String(timeZone)}" is no time zone: name it by its place, as "Europe/Berlin".`);
  }
  return {
    country: country ?? null,
    region,
    habits: region?.habits ?? AMERICAN_HABITS,
    now: (wall - Date.UTC(1899, 11, 30)) / DAY_MS,
    year: new Date(wall).getUTCFullYear(),
  };
}

export const isReader = (r: Reader | Refusal): r is Reader => !("code" in r);
