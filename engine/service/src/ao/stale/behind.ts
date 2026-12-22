// A record of versions that does not know of the work: the table or list of versions whose newest row is as old as it
// was, or, where the document keeps none, its "Last updated" or its version and date, while the text it speaks of
// changed. Said of changes in what the text says, not of a blank filled in, a typo or a look, and not where the newest
// day is about today's: a person wrote that row or that day for this very work.
import { spansOf } from "../../folder/results/excerpts.ts";
import type { Change } from "./changed.ts";
import { datesIn, type DateIn } from "./dates.ts";
import type { Place } from "./places.ts";
import { versionIn, versionRecords, type VersionRecord } from "./records.ts";

export interface Behind {
  readonly place: Place;
  readonly kind: "record" | "stamp";
  /** The version the document gives itself since the work, where it changed. */
  readonly version: string | null;
  /** Whether the record's newest row stands first. */
  readonly down: boolean;
}

const UPDATED =
  /(?:(?:last|zuletzt|dernière|última|ultimo|ultima|laatst|senast|sidst|sist|ostatnia) \p{L}+|(?<!\p{L})(?:updated|revised|aktualisiert|actualizado|aggiornato|bijgewerkt|uppdaterad|opdateret|oppdatert|stand)):?(?: (?:on|am|le|el|il|op|den))? *(?=\p{N}|\p{L}+ \p{N})/iu;
const BLANK = /_{3,}|\.{5,}|…{2,}|☐|\[[^\]]*\]/u;
const DAY_MS = 86_400_000;

/** Whether the day is about `today`, or none a comparison can tell. */
function about(day: DateIn | null, today: string): boolean {
  const d = day?.days[0];
  if (d === undefined || d.y === null) return true;
  if (d.d === null) return today.startsWith(`${d.y}-${String(d.m).padStart(2, "0")}`);
  const days = (Date.UTC(d.y, d.m - 1, d.d) - Date.parse(`${today}T00:00:00Z`)) / DAY_MS;
  return days >= -1 && days <= 14;
}

const words = (text: string): number => (text.match(/[\p{L}\p{N}]+/gu) ?? []).length;

/** Whether a place says something else than before: three words or more, and no blank filled in. */
function reworded(was: Place, now: Place): boolean {
  if (was.text === now.text || was.text.trim() === "" || BLANK.test(was.text)) return false;
  const spans = spansOf(was.text, now.text);
  const taken = spans.reduce((n, s) => n + words(was.text.slice(...s.was)), 0);
  const put = spans.reduce((n, s) => n + words(now.text.slice(...s.now)), 0);
  return taken > 0 && taken + put > 3;
}

const inText = (p: Place): boolean => p.kind !== "running" && p.kind !== "unseen";

/** Whether the work changed what the text says, `own` the places of the records, and did not write it all anew. */
function changedText(before: readonly Place[], after: readonly Place[], own: ReadonlySet<string>, changes: readonly Change[]): boolean {
  const [had, has] = [before, after].map((ps) => new Map(ps.filter((p) => inText(p) && !own.has(p.id)).map((p) => [p.id, p])));
  if (had === undefined || has === undefined) return false;
  const valued = new Set(changes.flatMap((c) => c.pairs.map((p) => p.before.id)));
  const same = [...had.values()].filter((p) => has.get(p.id)?.text === p.text).length;
  if (same * 2 < had.size) return false;
  const gone = [...had.values()].some((p) => !has.has(p.id) && words(p.text) > 2);
  const come = [...has.values()].some((p) => !had.has(p.id) && words(p.text) > 2);
  return (
    gone ||
    come ||
    [...had.values()].some((p) => {
      const now = has.get(p.id);
      return now !== undefined && ((valued.has(p.id) && !BLANK.test(p.text)) || reworded(p, now));
    })
  );
}

const textOf = (r: VersionRecord): string => r.rows.map((p) => p.text).join("\n");

/** The document's stamps of its last change: "Last updated 2 March 2027", or its version with the day beside it. */
function stampsIn(places: readonly Place[]): { readonly place: Place; readonly day: DateIn }[] {
  return places.flatMap((p) => {
    const [day] = datesIn(p.text);
    if (day === undefined || p.lineless === true || p.text.length > 160) return [];
    const updated = UPDATED.exec(p.text.replace(/ \| /gu, " "));
    return versionIn(p) !== null || updated !== null ? [{ place: p, day }] : [];
  });
}

/** What the document says of its own versions that does not know of the work; null where nothing is behind. `today`: YYYY-MM-DD. */
export function behindIn(
  before: readonly Place[],
  after: readonly Place[],
  changes: readonly Change[],
  today: string,
): Behind | null {
  const [had, has] = [versionRecords(before), versionRecords(after)];
  const [was, now] = [had[0], has[0]];
  const own = new Set([...had, ...has].flatMap((r) => [...r.ids]));
  if (was === undefined && now !== undefined) return null;
  const version = changes.find((c) => c.now.k === "version")?.now.text ?? null;
  if (was !== undefined) {
    if (now === undefined || textOf(was) !== textOf(now)) return null;
    const { place, version: last, day } = now.newest;
    if (version !== null) return version === last ? null : { place, kind: "record", version, down: now.down };
    return about(day, today) || !changedText(before, after, own, changes)
      ? null
      : { place, kind: "record", version, down: now.down };
  }
  const old = new Map(before.map((p) => [p.id, p.text]));
  const stamps = stampsIn(after);
  const [first] = stamps;
  if (first === undefined || stamps.some((s) => old.get(s.place.id) !== s.place.text || about(s.day, today))) return null;
  const marks = new Set(stamps.map((s) => s.place.id));
  return changedText(before, after, marks, changes) ? { place: first.place, kind: "stamp", version, down: false } : null;
}
