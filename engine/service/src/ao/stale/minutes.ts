// Minutes of a meeting, mostly written over those of the one before, that say of themselves what cannot be: a next
// meeting on no later day than their own, their own minutes agreed at it, or those that the last ones agreed already,
// somebody present who sent apologies, a close before the start. Each is told only where the old file had it otherwise.
import { datesIn, sameDate, type DateIn } from "./dates.ts";
import { clocksIn } from "./in-step.ts";
import type { Place } from "./places.ts";

export interface MinuteOff {
  readonly place: Place;
  readonly kind: "next" | "agreed" | "both" | "close";
  readonly at: number;
  readonly shows: string;
  readonly seen: string;
}

const MINUTES = /(?<!\p{L})(?:minutes|notes of (?:the|a|our) \p{L}*\s?meeting|protokoll|niederschrift|compte[- ]rendu|procès[- ]verbal)(?!\p{L})/iu;
const MEETING = "(?:meetings?|sessions?|agm|egm|assembly|sitzung|treffen|versammlung|réunion|séance|assemblée)";
const NEXT = new RegExp(`(?<!\\p{L})(?:next|nächste[nrs]?|prochaine?)\\s+(?:(?!${MEETING})\\p{L}+\\s+){0,3}${MEETING}(?!\\p{L})`, "iu");
/** Another meeting than this one. */
const OTHER = /(?<!\p{L})(?:next|last|previous|earlier|nächste\p{L}*|letzte\p{L}*|vorige\p{L}*|prochaine?|dernière?|précédente?)(?!\p{L})/iu;
const AGREED = /(?<!\p{L})(?:agreed|approved|accepted|confirmed|signed|adopted|taken as read|genehmigt|angenommen|approuvée?s?|adoptée?s?)(?!\p{L})/iu;
/** "Karl Wren sends them out, as agreed" agrees no minutes. */
const AS_AGREED = /(?<!\p{L})as agreed(?!\p{L})/giu;
/** What stands before the day of a meeting back to its name or to a verb that sets it: "the offer of 12 February" is no such day. */
const SET = new RegExp(`(?:^|[:|–-]|(?<!\\p{L})(?:${MEETING}|is|be|held|place|set|fixed|again|meets?|ist|findet|est|lieu))(?:[^\\p{L}]|(?<!\\p{L})(?:on|at|for|the|am|um|den|le|à|\\p{L}+(?:day|tag|di)|mittwoch|mon|tues?|wed|thu(?:rs)?|fri|sat|sun)(?!\\p{L}))*$`, "iu");
const PRESENT = /^\s*(?:present|attendees|in attendance|attending|attended|anwesend|anwesende|teilnehmer\p{L}*|présents?)(?!\p{L})\s*(?:[:|\t–-]|$)/iu;
const APOLOGIES = /^\s*(?:apologies(?: for absence| received(?: from)?)?|absent|absentees|not present|entschuldigt|abwesend|excusés?|absents?)(?!\p{L})\s*(?:[:|\t–-]|$)/iu;
const CLOSED = /(?<!\p{L})(?:closed|ended|finished|concluded|adjourned|endete|schloss|geschlossen|levée)(?!\p{L})/iu;
/** Somebody who was there for a part of it. */
const PART = /(?<!\p{L})(?:until|till|from|left|arriv\p{L}*|joined|late|part|items?|bis|ab|online|by phone|proxy|for|on behalf|vertreten)(?!\p{L})/iu;

/** The first lines of the minutes, which say what they are and when the meeting was; and the most names under a list's heading. */
const [TOP, NAMES] = [10, 30];
/** A row of a label and its value has no more cells; a line of a date alone has no more characters. */
const [PAIR, SHORT] = [2, 40];
const OF_IT = /(?<!\p{L})(?:held|minutes|meetings?|date|when|time|start\p{L}*|protokoll|sitzung|datum|beginn|réunion|séance)(?!\p{L})/iu;

interface Own {
  readonly top: readonly Place[];
  readonly date: DateIn | null;
  readonly start: ReturnType<typeof clocksIn>[number] | null;
}
const lines = (places: readonly Place[]): Place[] => places.filter((p) => p.kind !== "running" && p.kind !== "unseen" && p.kind !== "aside" && p.text.trim() !== "");
const isWhole = (d: DateIn): boolean => d.days.length > 0 && d.days.every((x) => x.y !== null && x.d !== null);

/** The day and the start that minutes give for their own meeting; null where the file is none, or gives two. */
function ownOf(all: readonly Place[]): Own | null {
  // Up to the first heading under the title's own lines.
  const line = all.findIndex((p) => p.kind !== "head");
  const part = all.findIndex((p, k) => line >= 0 && k > line && p.kind === "head");
  const top = all.slice(0, Math.min(TOP, part < 0 ? TOP : part));
  if (!top.some((p) => MINUTES.test(p.text))) return null;
  const own = top.filter((p) => !OTHER.test(p.text) && !AGREED.test(p.text) && !CLOSED.test(p.text) && (p.cells?.length ?? 0) <= PAIR && (OF_IT.test(p.text) || p.text.length <= SHORT));
  const [date, ...more] = own.flatMap((p) => datesIn(p.text).filter(isWhole));
  const [start, ...starts] = own.flatMap((p) => clocksIn(p.text));
  return { top, date: date === undefined || more.some((d) => !sameDate(d, date)) ? null : date, start: start === undefined || starts.some((c) => c.n !== start.n) ? null : start };
}

const count = (d: DateIn): number => Math.max(...d.days.map((x) => (x.y ?? 0) * 372 + x.m * 31 + (x.d ?? 0)));
const said = (d: DateIn): string => d.text;

const person = (entry: string): string | null => {
  const name = entry.replace(/\([^)]*\)/gu, " ").replace(/\s[–-]\s.*$/u, "").replace(/\s+/gu, " ").trim().replace(/[.]$/u, "");
  return !PART.test(entry) && /^(?:\p{Lu}[\p{L}.’'-]*\s){1,4}\p{Lu}[\p{L}’'-]+$/u.test(name) ? name : null;
};
/** The people that a list names, "Present: Ines Ode (chair), Karl Wren" or one a line under its heading, each with its place. */
function peopleIn(all: readonly Place[], heads: RegExp): { readonly name: string; readonly place: Place }[] {
  return all.flatMap((p, k) => {
    const text = p.cells === undefined ? p.text : p.cells.join(" | ");
    const m = heads.exec(text);
    if (m === null) return [];
    const rest = text.slice(m[0].length);
    const under = all.slice(k + 1, k + 1 + NAMES);
    const end = under.findIndex((q) => q.kind === "head" || PRESENT.test(q.text) || APOLOGIES.test(q.text) || person(q.text.split(",")[0] ?? "") === null);
    const from = rest.trim() !== "" ? [{ text: rest, place: p }] : under.slice(0, end < 0 ? undefined : end).map((q) => ({ text: q.text, place: q }));
    return from.flatMap(({ text: t, place }) => t.split(/[,;|\n]|\s(?:and|und|et|&)\s/u).flatMap((e) => [person(e)].flatMap((name) => (name === null ? [] : [{ name, place }]))));
  });
}

function offIn(places: readonly Place[], last: Own | null, olds: ReadonlyMap<string, string>): MinuteOff[] {
  const all = lines(places);
  const own = ownOf(all);
  if (own === null) return [];
  const { date, start } = own;
  const next = all.flatMap((p, k): MinuteOff[] => {
    const under = all[k - 1];
    if (date === null || !(NEXT.test(p.text) || (under?.kind === "head" && NEXT.test(under.text) && p.kind !== "head")) || AGREED.test(p.text)) return [];
    const from = NEXT.exec(p.text)?.index ?? 0;
    const [d, ...more] = datesIn(p.text).filter((x) => x.at >= from);
    if (d === undefined || more.length > 0 || d.days.some((x) => x.d === null) || !SET.test(p.text.slice(0, d.at))) return [];
    const isLater = d.days.some((x) => x.y === null) ? !sameDate(d, date) : count(d) > count(date);
    return isLater ? [] : [{ place: p, kind: "next", at: d.at, shows: d.text, seen: `the next meeting is on "${d.text}", and these minutes are of ${said(date)}` }];
  });
  const agreed = all.flatMap((p): MinuteOff[] => {
    const under = all[all.indexOf(p) - 1];
    if (date === null || own.top.indexOf(p) === 0 || !AGREED.test(p.text.replace(AS_AGREED, "")) || !(/minutes|protokoll|procès/iu.test(p.text) || (under !== undefined && MINUTES.test(under.text)))) return [];
    const [d, ...more] = datesIn(p.text);
    if (d === undefined || more.length > 0 || d.days.some((x) => x.d === null)) return [];
    if (sameDate(d, date)) return [{ place: p, kind: "agreed", at: d.at, shows: d.text, seen: `the minutes of "${d.text}" are agreed at the meeting of that very day, ${said(date)}` }];
    const isKept = last?.date != null && !sameDate(last.date, date) && count(last.date) < count(date) && (olds.get(p.id) ?? "").includes(d.text) && !sameDate(d, last.date);
    return isKept && last?.date != null ? [{ place: p, kind: "agreed", at: d.at, shows: d.text, seen: `the minutes of "${d.text}" are agreed here, as they were on ${said(last.date)} already, and these are of ${said(date)}` }] : [];
  });
  const away = peopleIn(all, APOLOGIES);
  const both = peopleIn(all, PRESENT).flatMap(({ name, place }): MinuteOff[] =>
    away.some((a) => a.name.toLowerCase() === name.toLowerCase()) ? [{ place, kind: "both", at: Math.max(0, place.text.indexOf(name)), shows: name, seen: `"${name}" is among those present and among the apologies` }] : [],
  );
  const close = all.slice(1).flatMap((p): MinuteOff[] => {
    const [end, ...more] = CLOSED.test(p.text) ? clocksIn(p.text) : [];
    if (start === null || end === undefined || more.length > 0 || own.top.includes(p) || !/meeting|sitzung|séance|réunion|versammlung/iu.test(p.text) || end.n > start.n) return [];
    const half = (t: string): boolean => /[ap]\.?m/iu.test(t);
    // "10.00" to "1.15", and one that runs past midnight.
    const [noon, night] = [end.n + 720 - start.n, end.n + 1440 - start.n];
    return half(start.text) !== half(end.text) || (!half(end.text) && noon < 360) || night < 360 ? [] : [{ place: p, kind: "close", at: end.at, shows: end.text, seen: `the meeting closes at "${end.text}", and it was to start at ${start.text}` }];
  });
  return [...next, ...agreed, ...both, ...close];
}

export function minutesOff(before: readonly Place[], after: readonly Place[]): MinuteOff[] {
  const olds = new Map(before.map((p) => [p.id, p.text]));
  const had = new Set(offIn(before, null, new Map()).map((o) => `${o.kind} ${o.shows}`));
  const last = before.length === 0 ? null : ownOf(lines(before));
  return offIn(after, last, olds).filter((o) => !had.has(`${o.kind} ${o.shows}`));
}
