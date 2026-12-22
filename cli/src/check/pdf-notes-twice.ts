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

export function notesTwice({ was, now }: PdfLook): Finding[] {
  const had = new Set((was?.model.notes ?? []).map((n) => n.text));
  const fresh = now.model.notes.filter((n) => KINDS[n.kind] !== undefined && n.replyTo === null && !had.has(n.text) && (n.text ?? "").trim().split(/\s+/u).length >= LEAST_WORDS);
  const pairs = fresh.flatMap((a, k) => {
    const b = fresh.slice(k + 1).find((n) => twin(a, n));
    return b === undefined ? [] : [{ a, b }];
  });
  const [first] = pairs;
  if (first === undefined) return [];
  const pages = [...new Set(pairs.flatMap(({ a }) => now.model.pages.filter((p) => p.key === a.page)))].map((p) => pageName(now.model, p));
  const ways = listed([first.a, first.b].map((n) => KINDS[n.kind] ?? "").toSorted());
  const one = pairs.length === 1;
  return [
    {
      key: `notes twice ${pairs.map(({ a }) => a.text ?? "").join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : `pages ${listed(pages.map((p) => p.replace("page ", "")))}`,
      seen: `${one ? `the new note "${cut(first.a.text ?? "", 48)}" is` : `${pairs.length} new notes are`} there twice, on ${ways} with the same words, so a list of comments shows ${one ? "it" : "each"} twice`,
      fix: `Keep the words on one of the two`,
      rank: 3,
    },
  ];
}
