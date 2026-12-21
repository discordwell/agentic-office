// What a drawing lacks of the words its source holds. A word is lacking when its letters stand nowhere on the pages
// that are to show it; a word past a page's foot stands nowhere. Words of a script a PDF may hold in another order
// than it is written are not judged, nor are signs with no letter or digit.
import { lettersOf, type ReadPage } from "./pages-read.ts";

/** One place of the source, "slide 3's notes", with the words of it the drawing lacks, in their order. */
export interface Lacking {
  readonly where: string;
  readonly words: readonly string[];
}

/** Right-to-left scripts, and those whose signs join or stand before the letter they follow. */
const UNJUDGED = /[\u0590-\u08ff\u0900-\u109f\u1780-\u17ff\u0e00-\u0eff\ufb1d-\ufdff\ufe70-\ufeff]/u;

/** What parts two words: a space, or a mark of Chinese and Japanese, which set none. */
const BETWEEN = /[\s\u3000-\u3011\uff01\uff0c\uff0e\uff1a\uff1b\uff1f]+/u;

/** What pages show, as a word is looked for in it. */
export interface Shown {
  /** Every page's letters, as its lines read and as it draws them. */
  readonly whole: string;
  /** Each page's lines, a newline before and after each. */
  readonly pages: readonly string[];
}

/** What the pages show; no line past a page's foot. */
export function shownOn(pages: readonly ReadPage[]): Shown {
  const lines = pages.map((p) =>
    p.lines.filter((l) => l.rect.top < p.h && l.rect.bottom > 0).map((l) => l.letters),
  );
  return {
    whole: [...lines.map((l) => l.join("")), ...pages.map((p) => p.drawn)].join("\n"),
    pages: lines.map((l) => `\n${l.join("\n")}\n`),
  };
}

/** Whether a word stands on the pages: whole, or broken over the end of a line and the start of one on the next page. */
function stands(letters: string, shown: Shown): boolean {
  if (shown.whole.includes(letters)) return true;
  return shown.pages.some((page, i) =>
    Array.from({ length: letters.length - 1 }, (_, k) => k + 1).some(
      (k) =>
        page.includes(`${letters.slice(0, k)}\n`) &&
        shown.pages[i + 1]?.includes(`\n${letters.slice(k)}`) === true,
    ),
  );
}

/** The words of `texts`, a paragraph each, whose letters stand nowhere on the pages. */
export function lackingWords(texts: readonly string[], shown: Shown): string[] {
  return texts.flatMap((text) => {
    if (shown.whole.includes(lettersOf(text))) return [];
    return text.split(BETWEEN).filter((word) => {
      const letters = lettersOf(word);
      return letters !== "" && !UNJUDGED.test(word) && !stands(letters, shown);
    });
  });
}
