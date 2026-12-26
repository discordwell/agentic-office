// What a letter that was written anew for somebody else still has of the one before: "Dear Ms Berg" under the address of
// Per Strand, "Dear Ms Strand" under "Mr Per Strand", "Yours faithfully" after a name, "her dues" of Mr Strand, and
// initials in a table that its key does not explain. Certain of the old file, where each went with the other.
import type { Place } from "./places.ts";

export interface OfLetter {
  readonly place: Place;
  readonly kind: "greets" | "title" | "closes" | "running" | "pronoun" | "key";
  readonly at: number;
  readonly shows: string;
  /** What is seen, after the words that show it. */
  readonly seen: string;
}

const GREETING = /^\s*(?<hail>dear|hello|hi|good (?:morning|afternoon|evening)|sehr geehrte[rs]?|liebe[rs]?|guten tag|chère|chers?|estimad[oa]|kjære|kære|hei|beste|geachte|gentile|egregi[oa]) (?<who>\p{L}[^,:!?.\d]{1,60}(?:\. ?\p{L}[^,:!?.\d]{1,40})?)[,:!]?\s*$/iu;
const FEMALE = "mrs|ms|miss|mme|madame|frau|fru|mevrouw|señora|sra|signora";
const MALE = "mr|herr|hr|monsieur|meneer|señor|sr|signor";
const TITLE = new RegExp(`(?<!\\p{L})(?:(?<f>${FEMALE})|(?<m>${MALE}))\\.?(?= \\p{Lu})`, "iu");
const TITLES = new RegExp(`^(?:${FEMALE}|${MALE}|mx|dr|prof|professor|doctor|sir|dame|lord|lady|captain|cllr|councillor|rev|reverend)\\.?$`, "iu");
/** Whom a greeting names without saying who it is. */
const ANYBODY = /^(?:sirs?|madam|sir or madam|sir\/madam|all|both|everyone|everybody|team|colleagues?|friends?|members?|neighbours?|neighbors?|customers?|residents?|tenants?|parents?|guests?|volunteers?|damen und herren|kolleg\p{L}*|there|reader|applicant|editor|chair|secretary|treasurer|committee|board|trustees?|partners?|supporters?|students?|families|family|hiring manager|landlord|owner|occupier)(?!\p{L})/iu;
/** Lines above the greeting that may hold the address, and the longest of them. */
const [ABOVE, LINE] = [12, 70];
/** The most words of a person's name. */
const NAME = 4;

const wordsOf = (text: string): string[] => text.split(/[^\p{L}’'-]+/u).filter((w) => w !== "");
const holds = (text: string, word: string): boolean => wordsOf(text).some((w) => w.toLowerCase() === word.toLowerCase());
const titleOf = (text: string): "f" | "m" | null => {
  const g = TITLE.exec(text)?.groups;
  return g === undefined ? null : g["f"] !== undefined ? "f" : "m";
};
/** The names of a greeting: "Ms Berg" gives "Berg"; none of one that greets anybody. */
const namesIn = (who: string): string[] => (ANYBODY.test(who.trim()) ? [] : wordsOf(who).filter((w) => /^\p{Lu}/u.test(w) && !TITLES.test(w)));
/** Words by which a line of an address is a firm's, a house's or a street's. */
const NOBODY = /(?<!\p{L})(?:the|ltd|limited|llp|plc|inc|llc|gmbh|ag|co|company|club|society|council|trust|school|college|university|office|committee|board|department|association|group|services?|centre|center|house|court|street|road|lane|avenue|square|park|quay|farm|hospital|surgery|bank|hotel|marine|partners|solicitors|&)(?!\p{L})/iu;
/** A line that is a person's name: a title and a name, or two to four words with a capital each. */
const isPerson = (text: string): boolean => {
  const t = text.trim().replace(/^(?:to|for the attention of|attn\.?|fao):? /iu, "");
  return TITLE.test(t) || (!NOBODY.test(t) && /^\p{Lu}[\p{Ll}’']+(?:-\p{Lu}\p{Ll}+)?(?: (?:\p{Lu}\.|\p{Lu}[\p{Ll}’']+(?:-\p{Lu}\p{Ll}+)?|de|van|von|der|den)){1,3}$/u.test(t));
};

interface Letter {
  readonly place: Place;
  readonly who: string;
  /** The words of the greeting as they stand, less their comma. */
  readonly shows: string;
  readonly above: readonly Place[];
  readonly after: readonly Place[];
}
function lettersOf(places: readonly Place[]): Letter[] {
  const lines = places.filter((p) => (p.kind === "line" || p.kind === "head") && p.cells === undefined && p.text.trim() !== "");
  return lines.flatMap((place, k): Letter[] => {
    const who = place.text.length > LINE ? undefined : GREETING.exec(place.text)?.groups?.["who"];
    if (who === undefined) return [];
    const next = lines.slice(k + 1).findIndex((p) => GREETING.test(p.text));
    return [{ place, who, shows: place.text.trim().replace(/[,:!]$/u, ""), above: lines.slice(Math.max(0, k - ABOVE), k).filter((p) => p.text.length <= LINE), after: lines.slice(k + 1, next < 0 ? undefined : k + 1 + next) }];
  });
}

const CLOSING = /^\s*yours (?<how>faithfully|sincerely)[,.]?\s*$/iu;
const howOf = (l: Letter): { readonly place: Place; readonly how: string } | null => {
  const place = l.after.find((p) => CLOSING.test(p.text));
  return place === undefined ? null : { place, how: (CLOSING.exec(place.text)?.groups?.["how"] ?? "").toLowerCase() };
};
/** "Dear members" may close either way. */
const isRightClose = (l: Letter, how: string): boolean => (how === "sincerely" ? !/(?<!\p{L})(?:sirs?|madam)(?!\p{L})/iu.test(l.who) : namesIn(l.who).length === 0);

/** `pages`: what every page repeats now. */
function ofLetter(was: Letter, now: Letter, pages: readonly Place[]): OfLetter[] {
  const at = Math.max(0, now.place.text.indexOf(now.shows));
  const out: OfLetter[] = [];
  const [olds, news] = [namesIn(was.who), namesIn(now.who)];
  // The line of the address that named the one greeted, and what stands there now.
  const line = was.above.find((p) => olds.some((n) => holds(p.text, n)) && isPerson(p.text));
  const olders = new Set(was.above.map((p) => p.text));
  const lineNow = line === undefined ? undefined : (now.above.find((p) => p.id === line.id) ?? now.above.find((p) => !olders.has(p.text) && isPerson(p.text)));
  if (lineNow !== undefined && news.length > 0) {
    const isNamed = now.above.some((p) => news.some((n) => holds(p.text, n)));
    const [greeted, addressed] = [titleOf(now.who), titleOf(lineNow.text)];
    if (!isNamed && isPerson(lineNow.text)) out.push({ place: now.place, kind: "greets", at, shows: now.shows, seen: `greets somebody else than the address above it names, "${lineNow.text.trim()}"` });
    else if (isNamed && greeted !== null && addressed !== null && greeted !== addressed && titleOf(was.who) === titleOf(line?.text ?? "")) out.push({ place: now.place, kind: "title", at, shows: now.shows, seen: `stands under "${lineNow.text.trim()}"` });
  }
  // "To Ms Tove Berg, 3 May 2027" at the head of the second page.
  // An address in one paragraph has the street and the town behind the name.
  const name = wordsOf(line?.text.split(/[\d\n,]/u)[0] ?? "").filter((w) => !TITLES.test(w));
  const old = name.length > NAME ? undefined : name.at(-1);
  if (lineNow !== undefined && line !== undefined && old !== undefined && isPerson(lineNow.text) && ![...now.above, ...now.after, now.place].some((p) => holds(p.text, old)))
    out.push(...pages.filter((p) => holds(p.text, old)).slice(0, 1).map((p): OfLetter => ({ place: p, kind: "running", at: 0, shows: p.text.trim(), seen: `names the one the letter went to before, and its address names "${lineNow.text.trim()}"` })));
  const [had, has] = [howOf(was), howOf(now)];
  if (had !== null && has !== null && isRightClose(was, had.how) && !isRightClose(now, has.how))
    out.push({ place: has.place, kind: "closes", at: 0, shows: has.place.text.trim().replace(/[,.]$/u, ""), seen: has.how === "faithfully" ? `is the close of a letter that greets nobody by name, and this one greets "${now.who.trim()}"` : `is the close of a letter that greets somebody by name, and this one greets "${now.who.trim()}"` });
  return out;
}

const capital = (words: string): string => words.split("|").map((w) => w.slice(0, 1).toUpperCase() + w.slice(1)).join("|");
const PERSON = new RegExp(`(?<!\\p{L})(?:${capital(FEMALE)}|${capital(MALE)})\\.? \\p{Lu}[\\p{L}’'-]+(?: \\p{Lu}[\\p{L}’'-]+)*`, "gu");
const SAID: Readonly<Record<"f" | "m", RegExp>> = { f: /(?<!\p{L})(?:she|her|hers|herself)(?!\p{L})/giu, m: /(?<!\p{L})(?:he|him|his|himself)(?!\p{L})/giu };
/** The one kind of title that a text gives its people; null where it has none, or both. */
function titled(text: string): { readonly is: "f" | "m"; readonly name: string } | null {
  const all = [...text.matchAll(PERSON)].map((m) => ({ is: titleOf(m[0]), name: m[0] }));
  const [first] = all;
  return first?.is == null || all.some((x) => x.is !== first.is) ? null : { is: first.is, name: first.name };
}
/** "Mr Strand has paid her dues", where it was Ms Berg. */
function byPronouns(was: Place, now: Place): OfLetter[] {
  const [had, has] = [titled(was.text), titled(now.text)];
  if (had === null || has === null || had.is === has.is) return [];
  const [own, other] = [SAID[had.is], SAID[has.is]];
  if (was.text.match(own) === null || was.text.match(other) !== null || now.text.match(other) !== null) return [];
  const left = [...now.text.matchAll(own)];
  const [first] = left;
  if (first === undefined) return [];
  const words = [...new Set(left.map((m) => `"${m[0]}"`))];
  return [{ place: now, kind: "pronoun", at: first.index, shows: first[0], seen: `was said of ${had.name}, and the text names ${has.name} there now${words.length < 2 ? "" : `; so ${words.length === 2 ? "was" : "were"} ${words.slice(1).join(" and ")}`}` }];
}

const ENTRY = /(?<![\p{L}\d])(?<code>\p{Lu}{1,4}|\p{Lu}\p{Ll}) ?(?::|=|–|—) ?(?<means>\p{L}[^,;|:=()]{2,60})/gu;
/** The key of a text: what each short sign stands for. */
const keyIn = (text: string): Map<string, string> => new Map([...text.matchAll(ENTRY)].map((m) => [m.groups?.["code"] ?? "", (m.groups?.["means"] ?? "").trim()]));
/** Signs of a table's cells that the file's key does not explain, where it explained the ones that stood there. */
function byKeys(before: readonly Place[], after: readonly Place[], olds: ReadonlyMap<string, Place>): OfLetter[] {
  const keys = (places: readonly Place[]): Map<string, string>[] => places.filter((p) => p.cells === undefined && p.text.length < 400).map((p) => keyIn(p.text)).filter((k) => k.size > 1);
  const [had, ...others] = keys(before);
  const [has, ...more] = keys(after);
  if (had === undefined || has === undefined || others.length > 0 || more.length > 0) return [];
  return after.flatMap((p): OfLetter[] => {
    const was = olds.get(p.id);
    if (p.cells === undefined || was?.cells === undefined || was.cells.length !== p.cells.length || was.text === p.text) return [];
    return p.cells.flatMap((cell, c): OfLetter[] => {
      const [sign, old] = [cell.trim(), was.cells?.[c]?.trim() ?? ""];
      if (sign === old || !/^(?:\p{Lu}{1,4}|\p{Lu}\p{Ll})$/u.test(sign) || !had.has(old) || has.has(sign)) return [];
      const signs = [...has.keys()].map((k) => `"${k}"`);
      return [{ place: p, kind: "key", at: Math.max(0, p.text.indexOf(sign)), shows: sign, seen: `is not in the key, which explains ${signs.slice(0, 5).join(", ")}${signs.length > 5 ? " and others" : ""}` }];
    });
  });
}

/** What letters and texts about people still have of somebody else since a save. */
export function ofLettersIn(before: readonly Place[], after: readonly Place[]): OfLetter[] {
  const olds = new Map(before.map((p) => [p.id, p]));
  const pages = after.filter((p) => p.kind === "running");
  const had = new Map(lettersOf(before).map((l) => [l.place.id, l]));
  const letters = lettersOf(after).flatMap((l) => { const was = had.get(l.place.id); return was === undefined ? [] : ofLetter(was, l, pages); });
  const said = after.flatMap((p) => { const was = olds.get(p.id); return was === undefined || was.text === p.text || p.computed === true ? [] : byPronouns(was, p); });
  return [...letters, ...said, ...byKeys(before, after, olds)];
}
