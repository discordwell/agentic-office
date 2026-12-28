// What each call takes beside the files it is of, looked at once for all formats: a program may be in no typed language,
// and an option that no call has, or one with a value of another kind, must not be passed over in silence. One that only
// another call has is: a program may keep one set of options for all.
import type { CheckOptions } from "./check/types.ts";
import { among, date, file, flag, isFields, isFile, isList, isWords, misfit, namesOf, pages, whole, words, type Kind, type Kinds, type KindsOf, type Misfit } from "./kinds.ts";
import type { CallOptions, ChangeOptions, CompareOptions, CutOptions, JoinOptions, ReadOptions, Refused } from "./types.ts";

const country: Kind = { is: isWords, said: 'is the two letters of a country, as "DE"', code: "country_unknown" };
const timeZone: Kind = { is: isWords, said: 'is the name of a time zone, as "Europe/Berlin"', code: "time_zone_unknown" };
const limitMs: Kind = { is: (x) => typeof x === "number" && x >= 0, said: "is a number of milliseconds", code: "limit_unread" };
const day: Kind = { ...date, code: "date_unread" };
const rows: Kind = { ...whole, code: "rows_unread" };
/** Each format says itself what the name is for, and whether there may be none. */
const author: Kind = { is: () => true, said: "" };

interface Options {
  readonly read: ReadOptions;
  readonly change: ChangeOptions;
  readonly compare: CompareOptions;
  readonly join: JoinOptions;
  readonly origin: CallOptions;
  readonly cut: CutOptions;
  readonly make: CallOptions;
  readonly check: CheckOptions;
}
export type CallName = keyof Options;

const EVERY: KindsOf<CallOptions> = {
  signal: { is: (x) => x instanceof AbortSignal, said: "is an AbortSignal, as an AbortController has one", code: "signal_unread" },
};
/** Every option of every type above. */
const TAKES: { readonly [Call in CallName]: KindsOf<Options[Call]> } = {
  read: {
    only: among("facts"),
    part: words,
    slide: whole,
    fits: flag,
    pages: { ...pages, code: "pages_unread" },
    find: words,
    struck: flag,
    list: { is: isWords, said: "is an Excel table's name, a sheet that holds one list, or an address in a list", code: "list_unknown" },
    where: { is: isFields, said: 'says what a row holds under some headings, as { Boat: "Gig 1" }', code: "rows_unread" },
    from: rows,
    count: rows,
    country,
    now: day,
    timeZone,
    ...EVERY,
  },
  change: {
    author,
    tracked: flag,
    allOrNothing: flag,
    breakSignature: flag,
    onlyAsked: flag,
    now: day,
    timeZone,
    country,
    limitMs,
    books: { is: (x) => isFields(x) && Object.values(x).every(isFile), said: 'holds other workbooks by their file\'s name, as { "Rates.xlsx": bytes }', code: "books_unread" },
    ...EVERY,
  },
  compare: { country, ...EVERY },
  join: {
    author,
    tracked: flag,
    prefer: among("now", "theirs"),
    only: { is: (x) => isList(x, isWords), said: "is a list of the ids of changes", code: "only_unread" },
    now: day,
    country,
    timeZone,
    limitMs,
    never: { is: (x) => isFields(x) && isList(x["words"], isWords), said: 'holds a list of words, as { words: ["Ann Teal"] }', code: "never_unread" },
    ...EVERY,
  },
  origin: EVERY,
  cut: {
    styles: { is: (x) => x === "all" || isList(x, isWords), said: 'is "all" or a list of the names of styles, as ["Heading 1"]', code: "styles_unread" },
    beside: flag,
    ...EVERY,
  },
  make: EVERY,
  check: { against: { ...file, code: "file_unread" }, limitMs, ...EVERY },
};

const KNOWN: ReadonlySet<string> = new Set(Object.values(TAKES).flatMap((kinds) => Object.keys(kinds)));

function wrongIn(call: CallName, options: unknown): Pick<Misfit, "code" | "said"> | null {
  const kinds: Kinds = TAKES[call];
  if (!isFields(options)) return { code: null, said: `What \`${call}\` takes last is an object. It may have ${namesOf(kinds)}.` };
  const { date: day, ...others } = options;
  // `join` had this name for it once, and one who gives both means one day.
  if (day !== undefined && options["now"] === undefined) return { code: null, said: "The day is `now` in every call, and none has `date`." };
  const own = Object.fromEntries(Object.entries(others).filter(([name]) => Object.hasOwn(kinds, name) || !KNOWN.has(name)));
  return misfit(own, kinds, { who: `\`${call}\``, orNull: false });
}

/** Why a call cannot be made with these options; null where it can. */
export function optionsFault(call: CallName, options: unknown): Refused | null {
  const wrong = options === undefined || options === null ? null : wrongIn(call, options);
  return wrong === null ? null : { ok: false, refused: [{ edit: null, code: wrong.code ?? "options_unread", said: wrong.said }] };
}
