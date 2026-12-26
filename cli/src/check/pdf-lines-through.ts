// Lines that run through words of a PDF's page, in one line for the file: the leaders of a script's notes, and the rules
// of a table or a form that new words were set on and not over. A rule only as long as the words strikes them out.
import { cut, linesThrough, listed, pageName, some, type Finding } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

type Page = PdfLook["now"]["model"]["pages"][number];

/** Where in the height of its letters a rule strikes a word, over the baseline in shares of their size. */
const STRUCK = { from: 0.2, to: 0.5 };
/** The least share of the words that a rule runs through, and how far it goes on past them, in shares of the size. */
const RULE = { share: 0.6, past: 2, thin: 2 };

/** The words of a page that a level rule longer than they are runs through. */
function ruled(page: Page): string[] {
  const rules = page.strokes.filter((s) => s.open !== true && s.bottom - s.top <= RULE.thin);
  if (rules.length === 0) return [];
  return page.lines
    .filter((l) => !l.invisible && l.dir === 0 && l.aslant !== true && l.covered.length === 0 && (l.text.match(/[\p{L}\p{N}]/gu) ?? []).length >= 3)
    .filter(({ rect, base, spans }) => {
      const size = Math.max(...spans.map((s) => s.size));
      return rules.some((r) => {
        const up = (base - (r.top + r.bottom) / 2) / size;
        const shared = Math.min(r.x1, rect.x1) - Math.max(r.x0, rect.x0);
        return up > STRUCK.from && up < STRUCK.to && shared > RULE.share * (rect.x1 - rect.x0) && Math.max(r.x1 - rect.x1, rect.x0 - r.x0) > RULE.past * size;
      });
    })
    .map((l) => l.text);
}

function onRules({ was, now }: PdfLook): Finding[] {
  // What is left of a line that stood there, as beside a black box, was struck out before.
  const had = (was?.model.pages ?? []).flatMap((p) => p.lines.map((l) => l.text)).join("\n");
  return now.model.pages.flatMap((page): Finding[] => {
    const words = ruled(page).filter((w) => !had.includes(w));
    if (words.length === 0) return [];
    const at = pageName(now.model, page);
    return [{ key: `on a rule ${at}`, at, seen: `a line runs through the words ${some(words.map((w) => `"${cut(w, 40)}"`))}`, fix: "Move the words up or down, clear of the line", rank: 2 }];
  });
}

export const linesCross = (look: PdfLook): Finding[] => [...newLinesIn(look), ...onRules(look)];

function newLinesIn({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const crossed = linesThrough(was, now);
  if (crossed.length === 0) return [];
  const pages = crossed.map(({ page }) => pageName(now.model, page));
  const [words, stood] = [crossed.flatMap((c) => c.words), crossed.flatMap((c) => c.stood)];
  const quoted = (all: readonly string[]): string => some(all.map((w) => `"${cut(w, 40)}"`));
  const through = [...(words.length === 0 ? [] : [`the new words ${quoted(words)}`]), ...(stood.length === 0 ? [] : [`${pages.length === 1 ? "the page's" : "the pages'"} own words ${quoted(stood)}`])];
  return [
    {
      key: `lines through ${[...words, ...stood].join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : `pages ${listed(pages.map((p) => p.replace("page ", "")))}`,
      seen: `new lines run through ${listed(through)}`,
      fix: "Set each note beside what it speaks of, or lead its line round the words",
      rank: 2,
    },
  ];
}
