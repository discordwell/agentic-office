// What a program gives a call beside files and edits, an object of names, looked at name by name: a program may be in no
// typed language, and a name that nothing reads, or a value of another kind, must not be passed over in silence.
import { and } from "@agentic-office/service/ao";

export type Fields = Readonly<Record<string, unknown>>;
export interface Kind {
  readonly is: (x: unknown) => boolean;
  /** What it is, after its name. */
  readonly said: string;
  /** Where a refusal has a code of its own. */
  readonly code?: string;
  /** It cannot be left out. */
  readonly needed?: true;
  /** What its own names are, where it is an object, or each one of a list where it has any. */
  readonly holds?: Kinds;
}
export type Kinds = Readonly<Record<string, Kind>>;
/** The kinds of all names of a type: it gets no name that they do not say. */
export type KindsOf<T> = Readonly<Record<keyof T, Kind>>;

export const isWords = (x: unknown): x is string => typeof x === "string";
export const isFields = (x: unknown): x is Fields => typeof x === "object" && x !== null && !Array.isArray(x);
export const isFile = (x: unknown): x is Uint8Array => x instanceof Uint8Array;
export const isList = (x: unknown, holds: (one: unknown) => boolean): boolean => Array.isArray(x) && x.every(holds);

export const flag: Kind = { is: (x) => typeof x === "boolean", said: "is true or false" };
export const words: Kind = { is: isWords, said: "is words" };
export const file: Kind = { is: isFile, said: "is the bytes of a file, a Uint8Array" };
export const date: Kind = { is: (x) => x instanceof Date && !Number.isNaN(x.getTime()), said: "is a Date" };
export const whole: Kind = { is: (x) => Number.isInteger(x) && (x as number) >= 0, said: "is a whole number" };
export const pages: Kind = { is: (x) => isList(x, Number.isInteger), said: "is a list of the numbers of pages, from 1" };
export const among = (...all: readonly (string | number)[]): Kind => ({ is: (x) => all.some((one) => one === x), said: `is ${all.map((one) => JSON.stringify(one)).join(" or ")}` });
export const needed = (kind: Kind): Kind => ({ ...kind, needed: true });

export interface Misfit {
  /** Null where the kind has no code of its own. */
  readonly code: string | null;
  readonly said: string;
  /** Its place in the list it stands in, from 0. */
  readonly at: number | null;
}
export const namesOf = (kinds: Kinds): string => and(Object.keys(kinds).map((name) => `\`${name}\``));
const isLeftOut = (x: unknown, orNull: boolean): boolean => x === undefined || (orNull && x === null);

interface Whose {
  /** Who has these names, as a sentence calls it. */
  readonly who: string;
  /** Null is as good as left out. */
  readonly orNull: boolean;
  /** Where they stand in what was given; left out at its top. */
  readonly in?: string;
}

/** The first thing that is not as the kinds say. */
export function misfit(given: Fields, kinds: Kinds, { who, orNull, in: place }: Whose): Misfit | null {
  const no = (said: string, code: string | null = null): Misfit => ({ code, said, at: null });
  for (const [name, x] of Object.entries(given)) if (x !== undefined && !Object.hasOwn(kinds, name)) return no(`${place ?? who} has no \`${name}\`. It has ${namesOf(kinds)}.`);
  for (const [name, kind] of Object.entries(kinds)) {
    const x = given[name];
    if (kind.needed !== true && isLeftOut(x, orNull)) continue;
    if (!kind.is(x)) return no(`${place === undefined ? "" : `${place}: `}\`${name}\` ${kind.said}.`, kind.code);
    if (kind.holds === undefined) continue;
    for (const [at, one] of Array.isArray(x) ? x.entries() : [[null, x] as const]) {
      const wrong = isFields(one) ? misfit(one, kind.holds, { who, orNull, in: `${place === undefined ? "" : `${place}, `}\`${name}${at === null ? "" : `[${at}]`}\`` }) : null;
      if (wrong !== null) return { ...wrong, at };
    }
  }
  return null;
}

/** The same without what is null, which is left out. */
export const withoutNulls = (given: Fields, kinds: Kinds): Fields =>
  Object.fromEntries(
    Object.entries(given).flatMap(([name, x]) => {
      const holds = kinds[name]?.holds;
      if (x === null) return [];
      if (holds === undefined) return [[name, x]];
      return [[name, Array.isArray(x) ? x.map((one: unknown) => (isFields(one) ? withoutNulls(one, holds) : one)) : withoutNulls(x as Fields, holds)]];
    }),
  );
