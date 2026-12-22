// Links that draw a frame round their words, which a script gets when it says nothing of one, in a file whose own links
// drew none.
import { linksOf, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

const framesOf = (read: PdfRead): number[] => linksOf(read).flatMap((l) => (l.framed ? [read.model.pages.indexOf(l.on) + 1] : []));

export function newFrames({ was, now }: PdfLook): Finding[] {
  if (was === null || framesOf(was).length > 0) return [];
  const on = framesOf(now);
  const pages = [...new Set(on)].map((p) => `page ${p}`);
  if (on.length === 0) return [];
  const one = pages.length === 1;
  return [
    {
      key: `frames ${on.join(" ")}`,
      at: one ? (pages[0] ?? "") : "the file",
      seen: `${on.length === 1 ? "a link draws" : `${on.length} links draw`} a frame round ${on.length === 1 ? "its" : "their"} words${one ? "" : ` (${some(pages)})`}, where the file had none`,
      fix: `Write /Border [0 0 0] in ${on.length === 1 ? "the link" : "each of these links"}`,
      rank: 2,
    },
  ];
}
