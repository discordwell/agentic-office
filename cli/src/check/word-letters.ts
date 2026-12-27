// Letters typed one after the other in a Word file, to be printed in one go, of which a later one begins right under the
// one before: four letters on two pages. Said only of a file that is nothing but letters, each with a greeting, a close
// and a name: samples in a guide have a heading or a caption each, and a report holds more than the letter it quotes. A
// heading that is the name of whom the letter under it greets is no sample's.
import type { OpenDocument } from "@agentic-office/contracts";
import { breaks, wordRead, type Finding, type WordRead } from "@agentic-office/service/ao/check";
import { isClosing } from "../signing-words.ts";
import { fresh, type WordLook } from "./parts.ts";

type TextPara = WordRead["paras"][number];

const GREETING =
  /^(?:dear|hello|hi|to whom it may concern|kjære|hei|kära|käre|hej|kære|liebe[rs]?|hallo|sehr geehrte[rs]?|geachte|beste|lieve|chère?|bonjour|madame|monsieur|estimad[oa]s?|querid[oa]s?|gentil[ei]|egregi[oa]?|car[oai]|prezad[oa]s?|car[oa]s|szanown[aiy]\p{L}*|drog[ai])(?!\p{L})[^.?:;]{0,70}[,:!]?$/iu;
/** Of a letter that is still to be filled in or sent out to a list. */
const TO_FILL = /[«»[\]{}<>_]|…/u;
/** What captions and mails call themselves: "Letter 2", "Sample reply", "Sent: Monday". */
const CAPTION =
  /^(?:(?:the )?(?:first|second|third|final|\d+\S*) (?:letter|reminder|notice)|sample|template|example|letter|version|draft|option|annex|appendix|model|specimen|scenario|(?:brev|mal|eksempel|exempel|muster|vorlage|beispiel|ejemplo|modelo|exemple|modèle|lettre|carta|bijlage|voorbeeld|brief|anlage|vedlegg|bilaga)\b|(?:sent|from|gesendet|von|sendt|fra|envoyé|enviado|verzonden|skickat|från)\s*:)/iu;
/** What stands round a letter's own words, addresses, days and references, is short, and no more than so many lines. */
const SHORT = 14;
const ROUND = 16;
/** Lines of a title over them all. */
const TITLES = 4;
/** A close and the name after it stand so near. */
const NEAR = 3;

const wordsOf = (t: string): string[] => t.toLowerCase().match(/[\p{L}\p{M}'’]+/gu) ?? [];
/** How many of a line's first words close a letter; 0 for a line that does not begin so. */
function closes(p: TextPara): number {
  const words = wordsOf(p.said);
  return p.heading !== null || words.length > SHORT ? 0 : ([5, 4, 3, 2, 1].find((n) => n <= words.length && isClosing(words.slice(0, n))) ?? 0);
}
const greets = (p: TextPara): boolean => p.heading === null && GREETING.test(p.said) && !TO_FILL.test(p.said);
const isShort = (p: TextPara): boolean => p.said.split(" ").length <= SHORT;

/** A letter by the places of its greeting, its close and its name among the lines. */
export interface Letter {
  readonly from: number;
  readonly to: number;
}

/** The letters a file is made of; none where it holds anything else, or one of them has no close or no name. */
export function lettersIn(lines: readonly TextPara[]): Letter[] {
  const starts = lines.flatMap((p, k) => (greets(p) ? [k] : []));
  const letters = starts.flatMap((from, i): Letter[] => {
    const end = starts[i + 1] ?? lines.length;
    const close = lines.findIndex((p, k) => k > from && k < end && closes(p) > 0);
    const line = lines[close];
    if (line === undefined) return [];
    if (wordsOf(line.said).length > closes(line)) return [{ from, to: close }];
    const name = lines.findIndex((p, k) => k > close && k <= close + NEAR && k < end && isShort(p) && /\p{Lu}/u.test(p.said));
    return name < 0 ? [] : [{ from, to: name }];
  });
  return letters.length < 2 || letters.length < starts.length ? [] : letters;
}

export const NAMES: RegExp = /\p{Lu}[\p{L}\p{M}'’-]{2,}/gu;
/** Whether a heading is the name of whom a letter greets: "Adrian Gorse", and "Dear Adrian," or "Dear Mr Gorse,". */
function isTo(head: TextPara, greeting: TextPara): boolean {
  const greeted = new Set(greeting.said.split(/\s+/u).slice(1).join(" ").match(NAMES) ?? []);
  return head.said.split(" ").length <= 6 && !CAPTION.test(head.said) && (head.said.match(NAMES) ?? []).some((w) => greeted.has(w));
}
/** Words over the first letter that call them all samples. */
const SAMPLES = /\b(?:samples?|templates?|examples?|models?|specimens?|guides?|muster|vorlagen?|beispiele?|ejemplos?|modelos?|exemples?|modèles?)\b/iu;

/** Whether the lines round the letters are no more than addresses, days, references and what is enclosed, with no caption and no heading of one letter alone. */
function onlyLetters(lines: readonly TextPara[], letters: readonly Letter[]): boolean {
  const over = letters.map(({ from }, i) => lines.slice((letters[i - 1]?.to ?? -1) + 1, from));
  // Each under the name of whom it is to: that is left out, and with it a title of them all.
  const to = over.map((g, i) => g.findLastIndex((p) => p.heading !== null && isTo(p, lines[letters[i]?.from ?? 0] ?? p)));
  const isEach = to.every((k) => k >= 0) && !(over[0] ?? []).some((p) => SAMPLES.test(p.said));
  const title = isEach ? (over[0] ?? []).slice(0, to[0]) : [];
  if (title.length > TITLES || title.some((p) => !isShort(p))) return false;
  const gaps = [...over.map((g, i) => (isEach ? [...(i === 0 ? [] : g.slice(0, to[i])), ...g.slice((to[i] ?? 0) + 1)] : g)), lines.slice((letters.at(-1)?.to ?? 0) + 1)];
  const heads = gaps.slice(0, -1).map((g) => g.filter((p) => p.heading !== null).map((p) => p.said).join("\n"));
  return new Set(heads).size === 1 && gaps.every((g) => g.length <= ROUND && g.every((p) => isShort(p) && p.label === null && !CAPTION.test(p.said)));
}

function runOn(doc: OpenDocument): Finding[] {
  const read = wordRead(doc);
  if (read.view.stories.some((s) => s.blocks.some((b) => b.body.k === "text" && b.body.text.includes("MERGEFIELD")))) return [];
  const lines = read.paras.filter((p) => p.said !== "");
  const letters = lettersIn(lines);
  if (letters.length === 0 || !onlyLetters(lines, letters)) return [];
  const placeOf = (line: number): number => lines[line]?.index ?? 0;
  const on = letters.slice(1).filter(({ from }, i) => !read.paras.slice(placeOf(letters[i]?.to ?? 0), placeOf(from) + 1).some((p) => breaks(p.para)));
  if (on.length === 0) return [];
  const which = on.length < letters.length - 1 ? `${on.length} of them` : on.length === 1 ? "the second" : "all but the first";
  return [
    {
      key: "letters run on",
      at: "the text",
      seen: `${letters.length} letters stand in it one after the other, ${which} with no page break before ${on.length === 1 ? "it" : "them"}`,
      fix: "Begin each on a page of its own, so that they print one by one (python-docx: `paragraph_format.page_break_before = True` on its first line)",
      rank: 2,
    },
  ];
}
export const lettersRunOn = (at: WordLook): Finding[] => fresh(at, runOn);
