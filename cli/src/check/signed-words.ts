// Words put under another's name: a comment or a note that still names who wrote it and says something else than they
// wrote.
import { cut, pageName, reworded, signedKey, wordRead, type Finding, type Signed } from "@agentic-office/service/ao/check";
import { formatA1 } from "@agentic-office/types";
import type { BookLook, PdfLook, WordLook } from "./parts.ts";

const plain = (t: string): string => t.replace(/\s+/gu, " ").trim();

const found = (was: readonly Signed[], now: readonly Signed[], what: string): Finding[] =>
  reworded(was, now).map(({ from, to }) => ({
    key: signedKey(from.words),
    at: to.at,
    seen: `the ${what} there is signed ${to.author} and no longer says what they wrote, "${cut(from.words, 80)}"`,
    fix: `Leave their words as they were and put yours in a ${what} of your own, unless the request asks to reword theirs`,
    rank: 1,
  }));

export function wordsSigned({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  const of = (doc: WordLook["now"]): Signed[] =>
    [...wordRead(doc).view.wdoc.comments.values()].map((c) => {
      const words = plain(c.blocks.map((b) => b.pieces.map((p) => (p.k === "text" ? p.text : " ")).join("")).join(" "));
      return { author: plain(c.author), words, at: `the comment "${cut(words, 40)}"` };
    });
  return found(of(was), of(now), "comment");
}

export function notesSigned({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const of = ({ model }: BookLook["now"]): Signed[] =>
    model.sheets.flatMap((s) =>
      s.notes.map((n) => ({ author: plain(n.author), words: plain(n.text), at: `sheet "${s.name}", ${formatA1({ top: n.at.row, bottom: n.at.row, left: n.at.col, right: n.at.col }, null)}` })),
    );
  return found(of(was), of(now), "note");
}

export function pagesSigned({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const of = ({ model }: PdfLook["now"]): Signed[] =>
    model.notes.flatMap((n) => {
      const page = model.pages.find((p) => p.key === n.page);
      return page === undefined ? [] : [{ author: plain(n.author ?? ""), words: plain(n.text ?? ""), at: pageName(model, page) }];
    });
  return found(of(was), of(now), "note");
}
