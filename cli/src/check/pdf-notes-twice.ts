// New notes of a PDF whose words stand twice at one place, on the highlight and on a sign beside it, as a script puts
// them so that no viewer misses them: a list of comments shows each of them twice.
import { cut, listed, pageName, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

type Note = PdfRead["model"]["notes"][number];

/** Points a sign may stand above or below the words it is beside. */
const BESIDE = 12;
/** A word or two, "Typo", may well be said twice on a page. */
const LEAST_WORDS = 3;

const KINDS: Readonly<Record<string, string>> = { note: "a sign", highlight: "a highlight", underline: "an underline", strikeout: "a line through words", squiggly: "a wavy line" };
const level = (a: Note, b: Note): boolean => a.rect.top <= b.rect.bottom + BESIDE && b.rect.top <= a.rect.bottom + BESIDE;
const twin = (a: Note, b: Note): boolean => a.page === b.page && a.kind !== b.kind && a.text === b.text && a.author === b.author && level(a, b);

/** A new note's words with every mark of its page that carries them. */
type Told = readonly [Note, Note, ...Note[]];

export function notesTwice({ was, now }: PdfLook): Finding[] {
  const had = new Set((was?.model.notes ?? []).map((n) => n.text));
  const fresh = now.model.notes.filter((n) => KINDS[n.kind] !== undefined && n.replyTo === null && !had.has(n.text) && (n.text ?? "").trim().split(/\s+/u).length >= LEAST_WORDS);
  const beside = fresh.filter((n) => fresh.some((m) => twin(n, m)));
  const told = [...Map.groupBy(beside, (n) => JSON.stringify([n.page, n.author, n.text])).values()].flatMap(([a, b, ...more]): Told[] => (a === undefined || b === undefined ? [] : [[a, b, ...more]]));
  const [first] = told;
  if (first === undefined) return [];
  const pages = now.model.pages.filter((p) => told.some(([a]) => a.page === p.key)).map((p) => pageName(now.model, p));
  const ways = listed([...new Set(first.map((n) => KINDS[n.kind] ?? ""))].toSorted());
  const one = told.length === 1;
  const twice = told.every((t) => t.length === 2);
  const times = twice ? "twice" : one ? `${first.length} times` : "more than once";
  return [
    {
      key: `notes twice ${told.map(([a]) => a.text ?? "").join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : `pages ${listed(pages.map((p) => p.replace("page ", "")))}`,
      seen: `${one ? `the new note "${cut(first[0].text ?? "", 48)}" is` : `${told.length} new notes are`} there ${times}, on ${ways} with the same words, so a list of comments shows ${one ? "it" : "each"} ${times}`,
      fix: `Keep the words on one of ${twice ? "the two" : "them"}`,
      rank: 3,
    },
  ];
}
