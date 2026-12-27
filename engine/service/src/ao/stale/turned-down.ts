// What a vote, a decision or the state of a plan has turned down, told elsewhere as still to come: a slide on night
// hires says "Result: Not carried" since this work, and "Night hires start in May" stands on another as it stood.
import { tells } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";

export interface TurnedDown {
  /** What tells of it as to come, as it stood before the work. */
  readonly place: Place;
  readonly at: number;
  readonly shows: string;
  /** Where the outcome stands, with its words and what it is of. */
  readonly by: Place;
  readonly says: string;
  readonly of: string;
}

const DOWN = String.raw`(?:not (?:carried|passed|approved|agreed|adopted|accepted|granted|going ahead)|lost|rejected|defeated|declined|cancelled|canceled|called off|withdrawn|turned down|refused|scrapped)(?!\p{L})`;
const [IS_DOWN, RESULT, CELL] = [new RegExp(String.raw`(?<!\p{L})${DOWN}`, "iu"), new RegExp(String.raw`^\s*(?:result|outcome|decision|status|vote)\s*[:–—-]\s*${DOWN}`, "iu"), new RegExp(String.raw`^\s*${DOWN}\s*(?:[(,;:–—].*)?$`, "iu")];
/** "Motion 4: " before what a motion is about. */
const NUMBERED = /^\s*\p{L}[\p{L} ]*\d+[a-z]?\s*[:.–—-]\s*/u;
const verb = (of: string): RegExp => new RegExp(String.raw`(?<!\p{L})(?:${of})(?!\p{L})`, "iu");
const BEGINS = "starts?|begins?|opens?|launch(?:es)?|goes? live|takes? effect|comes? in(?:to)?|runs? from";
const [COMES, BEGUN] = [verb(`${BEGINS}|will|is to|are to|(?:is|are) (?:due|paid)|from next`), verb(BEGINS)];
/** A guest who declined and will send the invoices all the same: a name, each word with a capital, beside that answer. */
const [PERSON, DECLINED] = [/^\s*\p{Lu}[\p{L}'’.-]*(?:\s+\p{Lu}[\p{L}'’.-]*)+\s*$/u, /^\s*declined/iu];
/** What leaves it open, denies it or tells of the past. */
const OPEN = /(?<!\p{L})(?:not?|nor|never|if|whether|unless|until|once|would|could|should|might|subject to|propos\p{L}*|votes?|motions?|resolutions?|had|was|were|no longer|instead)(?!\p{L})|\?|n[’']t(?!\p{L})/iu;

/** The verb, and not the month. */
const MAY = /(?<!\p{L})may(?!\p{L})/u;

const words = (text: string): string[] => text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
/** The thing itself, where its name tells it from others: two words that say something. */
function thingIn(name: string): string[] | null {
  const own = words(name.replace(NUMBERED, "")).filter((w, k) => k > 0 || !/^(?:the|an?|our)$/u.test(w));
  return own.length > 6 || own.filter(tells).length < 2 ? null : own;
}

export function turnedDown(before: readonly Place[], after: readonly Place[]): TurnedDown[] {
  if (!after.some((p) => IS_DOWN.test(p.text))) return [];
  const [olds, stood] = [new Map(before.map((p) => [p.id, p.text])), new Set(before.map((p) => p.text))];
  /** The heading each place stands under. */
  const heads = new Map<Place, Place | null>();
  let head: Place | null = null;
  for (const p of after) {
    if (p.kind === "head") head = p;
    heads.set(p, head);
  }
  const seen = new Set<string>();
  return after.flatMap((by): TurnedDown[] => {
    if (stood.has(by.text) || IS_DOWN.test(olds.get(by.id) ?? "")) return [];
    const cell = by.cells?.findIndex((c, k) => k > 0 && CELL.test(c)) ?? -1;
    const under = heads.get(by) ?? null;
    const name = cell > 0 ? by.cells?.find((c) => /\p{L}/u.test(c)) : by.cells === undefined && by.kind === "line" && RESULT.test(by.text) ? under?.text : undefined;
    const thing = name === undefined ? null : thingIn(name);
    if (thing === null) return [];
    const comes = PERSON.test(name ?? "") && DECLINED.test(by.cells?.[cell] ?? "") ? BEGUN : COMES;
    const is = new RegExp(`(?<![\\p{L}\\p{N}])${thing.join("[^\\p{L}\\p{N}]+")}(?![\\p{L}\\p{N}])`, "iu");
    return after.flatMap((place): TurnedDown[] => {
      const at = is.exec(place.text)?.index;
      if (at === undefined || !stood.has(place.text) || (place.kind !== "line" && place.kind !== "aside") || (under !== null && heads.get(place) === under)) return [];
      const shows = sentenceAt(place.text, at);
      if (!comes.test(shows) || OPEN.test(shows) || MAY.test(shows) || IS_DOWN.test(shows) || seen.has(place.id)) return [];
      seen.add(place.id);
      return [{ place, at, shows: shows.trim(), by, says: (cell > 0 ? by.cells?.[cell] : by.text)?.trim() ?? "", of: thing.join(" ") }];
    });
  });
}
