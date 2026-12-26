// A page number typed as a figure in a Word file's header or footer, "Page 1", which every page then shows: Word counts
// the pages only where a field stands. A file whose sections each type their own, as one made from a PDF, is right. And
// the number a field shows typed once more at the end of the words before it, "Subject to contract1", as a script leaves
// it that takes all a paragraph shows for its words and writes them back.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, type Named } from "../../core/index.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";
import { fieldsIn, type Field } from "./word-fields.ts";
import { PAGE, wordsIn } from "./word-contents.ts";
import { wordRead, type WordRead } from "./word-read.ts";
import { over, tokensOf, wordsAt } from "./word-tokens.ts";

const NUMBER = /^(?:.*[|·•–—-]\s*)?((?:page|side|seite|página|pagina|sida|sivu|strona|стр\.?)\s\d{1,3}(?:\s?(?:of|av|af|von|de|di|van|z|\/)\s?\d{1,3})?)$/iu;

export interface TypedPage {
  readonly words: string;
  readonly at: "header" | "footer";
}

const endsOf = (r: WordRead): WordRead["view"]["wdoc"]["stories"] => r.view.wdoc.stories.filter((s) => /^(?:hdr|ftr)/u.test(s.scope));
const placeOf = (scope: string): TypedPage["at"] => (scope.startsWith("hdr") ? "header" : "footer");

/** The words of each paragraph in a file's headers and footers. */
export const runningWords = (doc: OpenDocument): TypedPage[] =>
  endsOf(wordRead(doc)).flatMap((s) => tokensOf(s.named, "w:p").map((p) => ({ words: wordsAt(s.named, p), at: placeOf(s.scope) })));

/** The line of a header or a footer that numbers the pages by a field, its words "" where a field of it keeps none in
 *  the file; null where nothing numbers them. */
export function pageLine(doc: OpenDocument): TypedPage | null {
  for (const s of endsOf(wordRead(doc))) {
    const fields = fieldsIn(s.named);
    const counts = fields.find((f) => f.name === "PAGE");
    if (counts === undefined) continue;
    const at = over(s.named, counts.at, "w:p");
    const isWhole = fields.every((f) => f.shows !== "" || over(s.named, f.at, "w:p") !== at);
    return { words: isWhole ? wordsAt(s.named, at) : "", at: placeOf(s.scope) };
  }
  return null;
}

/** Whether a file takes more than a page by its running text alone: what stands in tables may be a sheet of labels or a form. */
export const isOverPage = (doc: OpenDocument): boolean => wordRead(doc).paras.reduce((n, p) => n + (p.cell ? 0 : wordsIn(p)), 0) > PAGE;

/** Whether nothing in a file's headers and footers numbers a page. */
export const isUnnumbered = (doc: OpenDocument): boolean => pageLine(doc) === null && typedPage(doc) === null;

/** The page number typed in the header or the footer of a file of more than a page; null for none. */
export function typedPage(doc: OpenDocument): TypedPage | null {
  const r = wordRead(doc);
  const ends = endsOf(r);
  // Beside a field that counts, a typed "Page 1" can be the first page's own.
  if (pageLine(doc) !== null) return null;
  const typed = ends.flatMap((s): TypedPage[] => {
    const words = tokensOf(s.named, "w:p").flatMap((p) => NUMBER.exec(wordsAt(s.named, p))?.[1] ?? []);
    return words.map((w) => ({ words: w, at: placeOf(s.scope) }));
  });
  const [first, ...others] = typed;
  // Any two that differ are the numbers of their own pages.
  if (first === undefined || others.some((t) => t.words !== first.words)) return null;
  const turned = r.paras.slice(1).some(({ para }) => para.para.pageBreak === true || para.pieces.some((x) => x.k === "object" && x.construct === "break.page"));
  return turned || r.paras.reduce((n, p) => n + wordsIn(p), 0) > PAGE ? first : null;
}

/** A word in small letters and digits right behind it: not a version, "v1", nor a paper, "A4". */
const GLUED = /(?<!\p{L})\p{Ll}{4,}(\d+)\s*$/u;

/** The words typed in a field's paragraph before it, after any other field there. */
function typedBefore(n: Named, f: Field): string {
  let [out, within] = ["", 0];
  for (let i = over(n, f.at, "w:p") + 1; i > 0 && i < f.at; i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    const type = n.name[i] === "w:fldChar" ? attr(n, i, "w", "fldCharType") : null;
    if (type === "begin") within++;
    else if (type === "end") [out, within] = ["", within - 1];
    else if (n.name[i] === "w:fldSimple") [out, i] = ["", n.t.pair[i] ?? i];
    else if (within === 0 && n.name[i] === "w:t") out += textContent(n.t, i);
    else if (n.name[i] === "w:tab" || n.name[i] === "w:br") out += " ";
  }
  return out;
}

/** The words before a page number in the header or the footer that end in that same number; null for none. */
export function doubledPage(doc: OpenDocument): TypedPage | null {
  for (const s of endsOf(wordRead(doc)))
    for (const f of fieldsIn(s.named).filter((x) => x.name === "PAGE" && x.within === "" && x.shows !== "")) {
      const [words, digits] = GLUED.exec(typedBefore(s.named, f)) ?? [];
      if (words !== undefined && digits === f.shows) return { words: words.trim(), at: placeOf(s.scope) };
    }
  return null;
}
