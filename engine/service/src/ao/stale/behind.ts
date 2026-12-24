// A record of versions that does not know of the work: the table or list of versions whose newest row is as old as it
// was, or, where the document keeps none, its "Last updated" or its version and date, while the text it speaks of
// changed: the whole document's, or that of the section or the quoted document it stands in. Said of changes in what the
// text says, not of a blank filled in, a typo or a look, and not where the newest day is about today's or still to come: a
// person wrote that row or that day for this very work.
import { spansOf } from "../../folder/results/excerpts.ts";
import { sameRecord, type Change } from "./changed.ts";
import { datesIn, type DateIn } from "./dates.ts";
import { partsOf, type Part } from "./parts.ts";
import type { Place } from "./places.ts";
import { quotedIn, versionRecords, type VersionRecord } from "./records.ts";
import { versionIn } from "./version.ts";

export interface Behind {
  readonly place: Place;
  readonly kind: "record" | "stamp";
  /** The section or the quoted document it speaks for, by its heading; null for the whole file. */
  readonly of: string | null;
  /** The version that document gives itself since the work, where it changed. */
  readonly version: string | null;
  /** Whether the record's newest row stands first. */
  readonly down: boolean;
}

const UPDATED =
  /(?:(?:last|zuletzt|dernière|última|ultimo|ultima|laatst|senast|sidst|sist|ostatnia) (?:updat|revis|review|modif|chang|amend|edit|aktuali|geänd|überarb|bearb|geprüft|mise à jour|révis|relect|actuali|atuali|aggiorn|bijgew|gewijz|herzien|uppdat|ändr|revid|opdat|ændr|oppdat|endr|zmian)\p{L}*|(?<!\p{L})(?:updated|revised|aktualisiert|actualizado|aggiornato|bijgewerkt|uppdaterad|opdateret|oppdatert|stand)):?(?: (?:on|am|le|el|il|op|den))? *(?=\p{N}|\p{L}+ \p{N})/iu;
/** What stands before the day from which a text holds, which is no day of its last change. */
const HOLDS_FROM =
  /(?:effect|in force|valid|(?<!\p{L})appl(?:y|ies)(?!\p{L})|gültig|(?<!\p{L})gilt(?!\p{L})|in kraft|en vigueur|valable|en vigor|vigente|in vigore|válid|geldig|van kracht|giltig|gäller|gælder|gjelder|obowiązuj)[^.;|]*$/iu;
const BLANK = /_{3,}|\.{5,}|…{2,}|☐|\[[^\]]*\]/u;
const DAY_MS = 86_400_000;

/** Whether the day is about `today` or still to come, as that of a version in hand is, or none a comparison can tell. */
function about(day: DateIn | null, today: string): boolean {
  const d = day?.days[0];
  if (d === undefined || d.y === null) return true;
  if (d.d === null) return `${d.y}-${String(d.m).padStart(2, "0")}` >= today.slice(0, 7);
  return (Date.UTC(d.y, d.m - 1, d.d) - Date.parse(`${today}T00:00:00Z`)) / DAY_MS >= -1;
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

/** A state of the file, with whose each of its places are. */
interface State {
  readonly places: readonly Place[];
  readonly records: readonly VersionRecord[];
  readonly quoted: (p: Place) => Part | null;
}
const stateOf = (places: readonly Place[]): State => {
  const records = versionRecords(places);
  return { places, records, quoted: quotedIn(places, records) };
};

interface Work {
  readonly was: State;
  readonly now: State;
  readonly changes: readonly Change[];
  readonly today: string;
}

const known = (ps: readonly Place[]): ReadonlyMap<string, Place> => new Map(ps.map((p) => [p.id, p]));

/** Whether the work wrote most of the file anew, less its records and stamps, `own`. */
function anew({ was, now }: Work, own: ReadonlySet<string>): boolean {
  const [had, has] = [was.places.filter((p) => inText(p) && !own.has(p.id)), known(now.places)];
  return had.filter((p) => has.get(p.id)?.text === p.text).length * 2 < had.length;
}

/** Whether the work changed what the text says, of the places before and after it that count. */
function changedText(before: readonly Place[], after: readonly Place[], changes: readonly Change[]): boolean {
  const [had, has] = [known(before.filter(inText)), known(after.filter(inText))];
  const valued = new Set(changes.flatMap((c) => c.pairs.map((p) => p.before.id)));
  const lost = (from: ReadonlyMap<string, Place>, to: ReadonlyMap<string, Place>): boolean =>
    [...from.values()].some((p) => !to.has(p.id) && words(p.text) > 2);
  return (
    lost(had, has) ||
    lost(has, had) ||
    [...had.values()].some((p) => {
      const now = has.get(p.id);
      return now !== undefined && ((valued.has(p.id) && !BLANK.test(p.text)) || reworded(p, now));
    })
  );
}

/** Whether the work changed the text that a record or a stamp speaks for, `own` the places of those themselves. */
function touched(w: Work, own: ReadonlySet<string>, part: (s: State) => Part | null | undefined): boolean {
  const within = (s: State): Place[] => {
    const of = part(s);
    if (of === undefined) return [];
    return s.places.filter((p) => !own.has(p.id) && (of === null ? s.quoted(p) === null : of.ids.has(p.id)));
  };
  return !anew(w, own) && changedText(within(w.was), within(w.now), w.changes);
}

const textOf = (r: VersionRecord): string => r.rows.map((p) => p.text).join("\n");
const headOf = (part: Part | null): string | null => part?.head.id ?? null;

/** The version the document of a record gives itself since the work, where it changed. */
function versionNow({ now, changes }: Work, r: VersionRecord, last: string | null): string | null {
  const partOf = partsOf(now.places);
  const own = (p: Place): boolean => {
    const part = partOf(p);
    return part === null || part.first;
  };
  const of = changes.filter((c) => c.now.k === "version" && c.pairs.some((x) => headOf(now.quoted(x.after)) === headOf(r.part)));
  // In a later section of the file, one that is not the record's last can be of anything named there.
  const found = of.find((c) => c.was.text === last) ?? of.find((c) => r.part !== null || c.pairs.some((x) => own(x.after)));
  return found?.now.text ?? null;
}

/** What the records of one document lack, where none of them has a row for the work. */
function recordBehind(w: Work, records: readonly VersionRecord[]): Behind[] {
  const [first] = records;
  const left = records.every((r) => {
    const was = sameRecord(w.was.records, r);
    return was !== undefined && textOf(was) === textOf(r);
  });
  const r = records.find((x) => x.told) ?? first;
  if (r === undefined || !left) return [];
  const { place, version: last, day } = r.newest;
  const version = versionNow(w, r, last);
  const own = new Set([...w.was.records, ...w.now.records].flatMap((x) => [...x.ids]));
  const same = (s: State): Part | null | undefined =>
    r.part === null ? null : s.records.find((x) => headOf(x.part) === headOf(r.part))?.part;
  const kept = version === null ? about(day, w.today) || !touched(w, own, same) : version === last;
  return kept ? [] : [{ place, kind: "record", of: r.part?.head.text ?? null, version, down: r.down }];
}

interface Stamp {
  readonly place: Place;
  readonly day: DateIn;
  /** What it speaks for; undefined where nothing shows it. */
  readonly part: Part | null | undefined;
}

/** The document's stamps of its last change: "Last updated 2 March 2027", or its version with the day beside it. */
function stampsIn(places: readonly Place[]): Stamp[] {
  const partOf = partsOf(places);
  const found = places.flatMap((place) => {
    const updated = UPDATED.test(place.text.replace(/ \| /gu, " "));
    const day = datesIn(place.text).find((d) => updated || !HOLDS_FROM.test(place.text.slice(0, d.at)));
    if (day === undefined || place.lineless === true || place.text.length > 160) return [];
    if (!updated && versionIn(place) === null) return [];
    return [{ place, day, words: place.text.replace(day.text, "").replace(/\P{L}+/gu, " ").toLowerCase() }];
  });
  const last = places.findLastIndex((p) => inText(p) && words(p.text) > 3);
  return found.map(({ place, day, words: own }): Stamp => {
    const part = partOf(place);
    const alike = found.filter((x) => inText(x.place) && x.words === own).length > 1;
    if (!inText(place)) return { place, day, part: null };
    if (alike) return { place, day, part: part ?? undefined };
    const whole = part === null || part.first || (!part.appendix && places.indexOf(place) >= last);
    return { place, day, part: whole ? null : part };
  });
}

/** The stamps that do not know of the work, one for each part of the file whose words changed; none beside a record of it. */
function stampsBehind(w: Work, recorded: ReadonlySet<string | null>): Behind[] {
  const [had, stamps] = [known(w.was.places), stampsIn(w.now.places)];
  const old = stampsIn(w.was.places);
  const marks = new Set([...old, ...stamps].map((s) => s.place.id));
  return [...Map.groupBy(stamps, (s) => (s.part === undefined ? undefined : headOf(s.part)))].flatMap(([head, of]): Behind[] => {
    const [first] = of;
    if (head === undefined || first?.part === undefined || recorded.has(head)) return [];
    if (of.some((s) => had.get(s.place.id)?.text !== s.place.text || about(s.day, w.today))) return [];
    const part = (s: State): Part | null | undefined =>
      s === w.now ? first.part : old.find((x) => x.place.id === first.place.id)?.part;
    return touched(w, marks, part)
      ? [{ place: first.place, kind: "stamp", of: first.part?.head.text ?? null, version: null, down: false }]
      : [];
  });
}

/** What the document says of its own versions that does not know of the work; none where nothing is behind. `today`: YYYY-MM-DD. */
export function behindIn(before: readonly Place[], after: readonly Place[], changes: readonly Change[], today: string): Behind[] {
  const w: Work = { was: stateOf(before), now: stateOf(after), changes, today };
  const documents = Map.groupBy(w.now.records, (r) => headOf(r.part));
  const behind = [...documents.values()].flatMap((records) => recordBehind(w, records));
  const recorded = new Set([...w.was.records, ...w.now.records].map((r) => headOf(r.part)));
  return recorded.has(null) ? behind : [...behind, ...stampsBehind(w, recorded)];
}
