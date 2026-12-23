// Comments and notes that still name who wrote them and say something else than they wrote. One that goes on after their
// words, or has a word or two of them mended, is left alone, and so are a program's.
import { bagOf, similarity } from "../../core/compare/align.ts";
import type { Finding } from "./things.ts";

/** A comment or a note with the name of who wrote it. */
export interface Signed {
  readonly author: string;
  readonly words: string;
  readonly at: string;
}

/** Names that are no person's: what a program or an agent signs with. */
const PROGRAM = /^$|claude|openpyxl|python|\b(?:ai|agent|assistant|author|reviewer|user)\b/iu;
/** Of their words so many still stand where the comment is theirs, mended; and so many where it is that comment at all. */
const THEIRS = 0.8;
const SAME = 0.2;

const like = (a: Signed, b: Signed): number => similarity(bagOf(a.words.toLowerCase()), bagOf(b.words.toLowerCase()));

/** Each of `now` that stands for one of `was` under the same name, in other words. */
export function reworded(was: readonly Signed[], now: readonly Signed[]): { readonly from: Signed; readonly to: Signed }[] {
  const stands = ({ author, words }: Signed, among: readonly Signed[]): boolean => among.some((s) => s.author === author && s.words.includes(words));
  const gone = was.filter((s) => s.words !== "" && !PROGRAM.test(s.author) && !stands(s, now));
  return now.flatMap((to) => {
    if (to.words === "" || was.some((s) => s.words === to.words)) return [];
    const [from] = gone.filter((s) => s.author === to.author && like(s, to) >= SAME).toSorted((a, b) => like(b, to) - like(a, to));
    return from === undefined || like(from, to) >= THEIRS ? [] : [{ from, to }];
  });
}

const SIGNED = "signed ";
/** The key of a finding that these words no longer stand under the name of who wrote them; and the words such a finding is of, null for another. */
export const signedKey = (words: string): string => `${SIGNED}${words}`;
export const signedIn = ({ key }: Pick<Finding, "key">): string | null => (key.startsWith(SIGNED) ? key.slice(SIGNED.length) : null);
