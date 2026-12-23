// Comments and notes that still name who wrote them and say something else than they wrote. One that goes on after their
// words, or has a word or two of them mended, is left alone, and so are a program's. And those that name nobody: new
// ones under a name that a library puts there, and a person's whose name a program took off.
import { bagOf, similarity } from "../../core/compare/align.ts";
import type { Finding } from "./things.ts";

/** A comment or a note with the name of who wrote it. */
export interface Signed {
  readonly author: string;
  readonly words: string;
  readonly at: string;
  /** Whether nothing says why it has no name, where it has none: one of ao's own, or of a program nobody can tell. */
  readonly isBare?: boolean;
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

/** Names a library signs with where it is given none, or for itself; and LibreOffice each note of a workbook it saves. */
const FILLED_IN = /^(?:unknown(?: author)?|openpyxl|xlsxwriter|python(?:-docx|-pptx)?|pymupdf|pypdf|reportlab)$/iu;
/** Whether a name is nobody's; `also`: names that are nobody's in this format, in small letters. */
const isNobody = (author: string, also: readonly string[] = [""]): boolean => FILLED_IN.test(author) || also.includes(author.toLowerCase());

/** The notes of `now` that no note of `was` holds the words of, by the name of nobody they are signed with, where none of `was` is. */
export function unsigned(was: readonly Signed[], now: readonly Signed[], also: readonly string[]): Map<string, Signed[]> {
  const [words, names] = [new Set(was.map((s) => s.words)), new Set(was.map((s) => s.author))];
  return Map.groupBy(now.filter((s) => s.words !== "" && !(s.author === "" && s.isBare === true) && isNobody(s.author, also) && !words.has(s.words) && !names.has(s.author)), (s) => s.author);
}

/** The notes of persons in `was` that stand in `now` under a name of nobody. */
export function unnamed(was: readonly Signed[], now: readonly Signed[]): { readonly from: Signed; readonly to: Signed }[] {
  const theirs = was.filter((s) => s.words !== "" && !PROGRAM.test(s.author) && !isNobody(s.author) && !now.some((n) => n.words === s.words && n.author === s.author));
  return now.flatMap((to) => {
    const from = isNobody(to.author) ? theirs.find((s) => s.words === to.words) : undefined;
    return from === undefined ? [] : [{ from, to }];
  });
}

const UNSIGNED = "unsigned ";
/** The key of a finding that new notes carry this name of nobody; and whether a finding is one. */
export const unsignedKey = (author: string): string => `${UNSIGNED}${author}`;
export const isUnsigned = ({ key }: Pick<Finding, "key">): boolean => key.startsWith(UNSIGNED);
