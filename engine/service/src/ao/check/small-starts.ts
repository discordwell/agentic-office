// A sentence that a change starts with a small letter, "... in the first year. we may ...", in a text that starts its
// others with a capital; and a paragraph that began with a figure, "6 boats", and begins with a small word now, "six boats".
import type { OpenDocument } from "@agentic-office/contracts";
import { TOKENS } from "@agentic-office/contracts/marks";
import { languageOfWords, smallWordHits } from "../../core/index.ts";
import { plainText } from "../../core/pieces/text.ts";
import type { TextBody } from "../../core/pml/index.ts";
import { every, type DeckRead } from "./deck-things.ts";
import { wordRead } from "./word-read.ts";

/** Words that start a sentence beside those that tell a language (core/starters/language.ts). */
const MORE: Readonly<Record<string, string>> = {
  en: "we you they he she our your their his her its these those there here if when while after before once since until then please all each every both some most any no so but a an",
  de: "wir ihr sie es er unser wenn als nach bis alle jede jeder diese dieser dieses bitte aber",
  fr: "nous vous ils elles il elle si quand ces cette cet tous toutes chaque mais",
  es: "nosotros si cuando estos estas este esta todos todas cada pero",
  nl: "wij we ze hij zij als alle deze dit na maar",
  sv: "vi ni hon han när alla denna detta dessa men",
  da: "vi du hun han når hvis alle denne dette disse men",
  nb: "vi du hun han når hvis alle denne dette disse men",
};
const isPlain = (word: string, tag: string): boolean =>
  (MORE[tag] ?? "").split(" ").includes(word) || smallWordHits(word).some(([of, n]) => of === tag && n > 0);

/** Words of four letters or more that are cut short with a full stop inside a sentence. */
const CUT =
  /^(?:abbr|abzgl|admin|anon|approx|appt|aprox|assn|assoc|attn|bldgs?|blvd|bros|bzgl|cert|chap|coll|comm|conf|cont|corp|dept|depto|diff|dipl|dist|eigtl|elec|encl|engr|environ|equip|etcs?|evtl|excl|exec|exkl|febr?|figs|ggfs?|govt|hosp|incl|inkl|inst|intl|maint|manuf|messrs|mgmt|mins|misc|mths|natl|núms?|orig|págs?|paras?|pers|pkgs?|poss|pred|prep|pres|prev|prod|prof|prop|publ|qual|quant|recd|refs|reqd|resid|resp|secs|sect|sept|sogen|spec|specs|subj|suppl?|syst|tech|temp|univ|vols|yrs|zzgl|ziff)$/iu;
/** The end of a sentence, or of a word cut short, and the word after it, no web address, file name or figure being either. */
const NEXT = /(?<![\p{L}\p{N}.@/\\_])(\p{L}{4,})\. (?=(\p{L}+)(?![\p{L}\p{N}@/\\_-]|\.\S))/gu;
/** A word that stands alone behind the last sentence and joins it to the next line of a list, "The gate is shut. or". */
const JOINS = /^\p{Ll}+[\s,;:]*$/u;

/** Sentences with a capital from which on a text is one that starts them so, and how many times those with none. */
const LEAST = 3;
const TIMES = 3;
/** Letters shown on each side of the place. */
const ROUND = 40;

/** A paragraph's text with what its fields show, and one sign for any other object. */
const shown = (text: string): string => text.replace(/⟦field [^⟦⟧]*?: "([^⟦⟧]*)"⟧/gu, "$1").replace(TOKENS, "\uFFFC");
export const wordProse = (doc: OpenDocument): string[] => wordRead(doc).paras.flatMap((p) => (p.body === null ? [] : [shown(p.body.text)]));
const proseOf = (b: TextBody | null): string[] => (b?.paragraphs ?? []).map((p) => shown(plainText(p)));
export const deckProse = ({ deck }: DeckRead): string[] =>
  deck.slides.flatMap((s) => [...every(s.pieces).flatMap((p) => [...proseOf(p.text), ...(p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => proseOf(c.text)))]), ...proseOf(s.notes?.body ?? null)]);

export interface SmallStart {
  readonly start: string;
  /** The words round it. */
  readonly said: string;
  /** Of a paragraph's first word. */
  readonly first: boolean;
}

const FIGURE = /^\s*\d+ (\S.*)$/su;
const SMALL_WORD = /^\s*(\p{Ll}[\p{L}-]*) (\S.*)$/su;
/** The paragraphs of `now` that begin with a small word where they began with a figure, in a text whose others begin with a capital. */
function spelledOut(was: readonly string[], now: readonly string[]): SmallStart[] {
  const had = new Set(was);
  const figures = new Set(was.flatMap((t) => FIGURE.exec(t)?.[1]?.trim() ?? []));
  const small = now.filter((t) => /^\s*\p{Ll}/u.test(t));
  if (now.filter((t) => /^\s*\p{Lu}/u.test(t)).length < Math.max(LEAST, small.length * TIMES)) return [];
  return small.flatMap((t) => {
    const [, start = "", rest = ""] = SMALL_WORD.exec(t) ?? [];
    return start === "" || had.has(t) || !figures.has(rest.trim()) ? [] : [{ start, said: t.trim().length > ROUND ? `${t.trim().slice(0, t.trim().lastIndexOf(" ", ROUND))}…` : t.trim(), first: true }];
  });
}

/** The sentences of `now` that start small where `was` has none of the kind; each a paragraph, an object in it as one sign. */
export function smallStarts(was: readonly string[], now: readonly string[]): SmallStart[] {
  return [...spelledOut(was, now), ...insideStarts(was, now)];
}

function insideStarts(was: readonly string[], now: readonly string[]): SmallStart[] {
  const tag = languageOfWords(now.join(" "));
  if (tag === null) return [];
  const ends = now.flatMap((text) => [...text.matchAll(NEXT)].map((m) => ({ text, last: m[1] ?? "", start: m[2] ?? "", at: m.index })));
  const small = ends.filter((e) => /^\p{Ll}/u.test(e.start) && !CUT.test(e.last) && !JOINS.test(e.text.slice(e.at + e.last.length + 2)));
  if (ends.filter((e) => /^\p{Lu}/u.test(e.start)).length < Math.max(LEAST, small.length * TIMES)) return [];
  const [had, before] = [new Set(was), was.join("\n")];
  return small
    .filter((e) => isPlain(e.start, tag) && !had.has(e.text) && /^[^\p{L}]*\p{Lu}/u.test(e.text) && !before.includes(`${e.last}. ${e.start}`))
    .map(({ text, start, last, at }) => {
      // Whole words alone, on both sides.
      const from = at <= ROUND ? 0 : text.indexOf(" ", at - ROUND) + 1;
      const end = at + last.length + 2 + ROUND;
      const to = end >= text.length ? text.length : text.lastIndexOf(" ", end);
      return { start, said: `${from > 0 ? "…" : ""}${text.slice(from, to).trim()}${to < text.length ? "…" : ""}`, first: false };
    });
}
