// New lines that run through new words of a PDF's page, in one line for the file: the leaders of a script's notes.
import { cut, linesThrough, listed, pageName, some, type Finding } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

export function linesCross({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const crossed = linesThrough(was, now);
  if (crossed.length === 0) return [];
  const pages = crossed.map(({ page }) => pageName(now.model, page));
  const words = crossed.flatMap((c) => c.words);
  return [
    {
      key: `lines through ${words.join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : `pages ${listed(pages.map((p) => p.replace("page ", "")))}`,
      seen: `new lines run through the new words ${some(words.map((w) => `"${cut(w, 40)}"`))}`,
      fix: "Set each note beside what it speaks of, or lead its line round the words",
      rank: 2,
    },
  ];
}
