// A page number typed as a figure in a Word file's header or footer, "Page 1", which every page then shows: Word counts
// the pages only where a field stands. A file whose sections each type their own, as one made from a PDF, is right.
import type { OpenDocument } from "@agentic-office/contracts";
import { fieldsIn } from "./word-fields.ts";
import { PAGE, wordsIn } from "./word-contents.ts";
import { wordRead } from "./word-read.ts";
import { tokensOf, wordsAt } from "./word-tokens.ts";

const NUMBER = /^(?:.*[|·•–—-]\s*)?((?:page|side|seite|página|pagina|sida|sivu|strona|стр\.?)\s\d{1,3}(?:\s?(?:of|av|af|von|de|di|van|z|\/)\s?\d{1,3})?)$/iu;

export interface TypedPage {
  readonly words: string;
  readonly at: "header" | "footer";
}

/** The page number typed in the header or the footer of a file of more than a page; null for none. */
export function typedPage(doc: OpenDocument): TypedPage | null {
  const r = wordRead(doc);
  const ends = r.view.wdoc.stories.filter((s) => /^(?:hdr|ftr)/u.test(s.scope));
  // Beside a field that counts, a typed "Page 1" can be the first page's own.
  if (ends.some((s) => fieldsIn(s.named).some((f) => f.name === "PAGE"))) return null;
  const typed = ends.flatMap((s): TypedPage[] => {
    const words = tokensOf(s.named, "w:p").flatMap((p) => NUMBER.exec(wordsAt(s.named, p))?.[1] ?? []);
    return words.map((w) => ({ words: w, at: s.scope.startsWith("hdr") ? "header" : "footer" }));
  });
  const [first, ...others] = typed;
  // Any two that differ are the numbers of their own pages.
  if (first === undefined || others.some((t) => t.words !== first.words)) return null;
  const turned = r.paras.slice(1).some(({ para }) => para.para.pageBreak === true || para.pieces.some((x) => x.k === "object" && x.construct === "break.page"));
  return turned || r.paras.reduce((n, p) => n + wordsIn(p), 0) > PAGE ? first : null;
}
