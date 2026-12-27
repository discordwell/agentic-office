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
  /** When it was written, where the format says so of each. */
  readonly date?: string;
}

/** Names that are no person's: what a program or an agent signs with. */
const PROGRAM = /^$|claude|openpyxl|python|\b(?:ai|agent|assistant|author|reviewer|user)\b/iu;
/** Of their words so many still stand where the comment is theirs, mended; and so many where it is that comment at all. */
const THEIRS = 0.8;
const SAME = 0.2;

const like = (a: Signed, b: Signed): number => similarity(bagOf(a.words.toLowerCase()), bagOf(b.words.toLowerCase()));

/** Whether two are of two times: one that somebody took out, and one that they wrote after it. */
const isAnother = (from: Signed, to: Signed): boolean => (from.date ?? "") !== "" && (to.date ?? "") !== "" && from.date !== to.date;

/** Each of `now` that stands for one of `was` under the same name, in other words; no two stand for one, and the most alike go first. */
export function reworded(was: readonly Signed[], now: readonly Signed[]): { readonly from: Signed; readonly to: Signed }[] {
  const stands = ({ author, words }: Signed, among: readonly Signed[]): boolean => among.some((s) => s.author === author && s.words.includes(words));
  const gone = was.filter((s) => s.words !== "" && !PROGRAM.test(s.author) && !stands(s, now));
  const fresh = now.filter((s) => s.words !== "" && !was.some((o) => o.words === s.words));
  const pairs = gone.flatMap((from) => fresh.filter((to) => to.author === from.author && !isAnother(from, to)).map((to) => ({ from, to, alike: like(from, to) })));
  const taken = new Set<Signed>();
  const own = pairs.toSorted((a, b) => b.alike - a.alike).filter(({ from, to, alike }) => {
    if (alike < SAME || taken.has(from) || taken.has(to)) return false;
    taken.add(from).add(to);
    return true;
  });
  return own.filter(({ alike }) => alike < THEIRS).toSorted((a, b) => now.indexOf(a.to) - now.indexOf(b.to));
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

/** Words before a name as a note speaks to somebody, and what follows it where no comma does: "Piers can you" is said to Piers, "Piers is" of them. */
const GREETING = "(?:@|(?:hi|hello|hey|dear|ok|okay|thanks|thank you|yes|no|sorry|please)[ ,]+)?";
const ASKS = "(?: (?:can|could|will|would|do|did|have|are) you\\b| please\\b)";

/** The notes of `now` that stood in `was` and speak to a person all of whose own notes are out since: "Piers, can you mend these?", left among those that somebody else is to read. */
export function spokenTo(was: readonly Signed[], now: readonly Signed[]): { readonly note: Signed; readonly to: string }[] {
  const byName = Map.groupBy(
    was.filter((s) => s.words !== "" && !PROGRAM.test(s.author) && !isNobody(s.author)),
    (s) => s.author.split(/[\s,(]/u)[0] ?? "",
  );
  return [...byName].flatMap(([name, theirs]) => {
    const [first] = theirs;
    if (first === undefined || !/^\p{Lu}\p{L}+$/u.test(name) || now.some((n) => theirs.some((s) => s.author === n.author || s.words === n.words))) return [];
    const says = new RegExp(`^${GREETING}${name}(?:\\s*(?:[,:;–—-]|$)|${ASKS})`, "iu");
    return now.filter((n) => says.test(n.words) && was.some((s) => s.words === n.words && s.author === n.author)).map((note) => ({ note, to: first.author }));
  });
}

const UNSIGNED = "unsigned ";
/** The key of a finding that new notes carry this name of nobody; and whether a finding is one. */
export const unsignedKey = (author: string): string => `${UNSIGNED}${author}`;
export const isUnsigned = ({ key }: Pick<Finding, "key">): boolean => key.startsWith(UNSIGNED);
