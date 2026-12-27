// The signs of new notes that cover words of a PDF's page, the figure they speak of among them, in one line for the
// file; none where the file's own notes stand on its words too.
import { cut, listed, pageName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

type Model = PdfRead["model"];
type Note = Model["notes"][number];
type Page = Model["pages"][number];
type Rect = Note["rect"];

/** The side of the sign a viewer draws, from its rectangle's top left corner, whatever that rectangle's size. */
const SIGN = 20;
/** How much of a word's width and of its height a sign hides for it to be covered; of a long word's width, two letters do. */
const PART = 0.5;
const LETTERS = 8;

const signOf = ({ rect: r }: Note): Rect => ({ ...r, x1: r.x0 + SIGN, bottom: r.top + SIGN });
const isSign = (n: Note): boolean => n.kind === "note" && !n.hidden && n.replyTo === null;

export interface Word {
  readonly text: string;
  readonly rect: Note["rect"];
  /** "#rrggbb". */
  readonly ink: string;
}

/** The words of a page's upright lines, each with its place. */
export function wordsOf(page: Page): Word[] {
  return page.lines
    .filter((l) => l.dir === 0 && !l.invisible && l.aslant !== true)
    .flatMap((l) => l.spans.flatMap((s) =>
      [...s.text.matchAll(/[^\s_.…]\S*/gu)].map((m) => ({
        text: m[0],
        ink: s.color,
        rect: { ...s.rect, x0: s.xs[m.index * 2] ?? s.rect.x0, x1: s.xs[(m.index + m[0].length) * 2 - 1] ?? s.rect.x1 },
      })),
    ));
}

const covers = (sign: Rect, word: Rect): boolean =>
  Math.min(sign.x1, word.x1) - Math.max(sign.x0, word.x0) > Math.min(LETTERS, PART * (word.x1 - word.x0)) &&
  Math.min(sign.bottom, word.bottom) - Math.max(sign.top, word.top) > PART * (word.bottom - word.top);

/** The notes whose sign covers a word, each with the first such word and its page. */
const onWords = (model: Model, notes: readonly Note[]): { readonly page: Page; readonly word: string }[] =>
  model.pages.flatMap((page) => {
    const here = notes.filter((n) => n.page === page.key);
    const words = here.length === 0 ? [] : wordsOf(page);
    return here.flatMap((n) => {
      const word = words.find((w) => covers(signOf(n), w.rect));
      return word === undefined ? [] : [{ page, word: word.text }];
    });
  });

export function notesOnWords({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const had = new Set(was.model.notes.map((n) => `${n.author ?? ""} ${n.text ?? ""}`));
  const fresh = now.model.notes.filter((n) => isSign(n) && !had.has(`${n.author ?? ""} ${n.text ?? ""}`));
  const on = onWords(now.model, fresh);
  if (on.length === 0 || onWords(was.model, was.model.notes.filter(isSign)).length > 0) return [];
  const pages = [...new Set(on.map(({ page }) => pageName(now.model, page)))];
  const one = on.length === 1;
  return [
    {
      key: `notes on words ${on.map((o) => o.word).join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : `pages ${listed(pages.map((p) => p.replace("page ", "")))}`,
      seen: `the sign${one ? "" : "s"} of ${one ? "a new note covers" : `${on.length} new notes cover`} what the page prints there: ${some(on.map((o) => `"${cut(o.word, 40)}"`))}`,
      fix: `Move ${one ? "it" : "each"} into the margin beside the line it speaks of`,
      rank: 2,
    },
  ];
}
