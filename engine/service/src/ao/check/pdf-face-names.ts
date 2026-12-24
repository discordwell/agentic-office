// A typeface that a PDF only names, and does not hold, by a name in an old Chinese or Japanese encoding: a reader knows
// by that name how the page's bytes stand for letters. A program that saves the file with the name in UTF-8, as pypdf
// does, leaves the words as they are, and a reader shows other letters for them.
import { dictOf, nameOf, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { at, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import { decodeUtf8 } from "../../core/xml/index.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

const FAR = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;
/** Two lines begin on one spot, in points. */
const NEAR = { across: 4, down: 2 };

/** The words of the page that stand where words in such letters stood, and hold none now. */
function otherLetters(page: PageModel, old: PageModel): { readonly was: TextLine; readonly now: TextLine } | null {
  for (const was of old.lines) {
    if (!FAR.test(was.text)) continue;
    const now = page.lines.find((l) => Math.abs(l.base - was.base) < NEAR.down && Math.abs(l.rect.x0 - was.rect.x0) < NEAR.across);
    if (now !== undefined && !FAR.test(now.text) && /\p{L}/u.test(now.text)) return { was, now };
  }
  return null;
}

/** The names of the file's typefaces that are no plain ASCII, byte for byte: those in UTF-8, and those in an older encoding. */
function farNames(doc: ObjectDoc): { readonly utf8: ReadonlySet<string>; readonly older: ReadonlySet<string> } {
  const names = doc.refs().flatMap((ref) => {
    const value = doc.get(ref);
    const name = dictOf(value)?.has("BaseFont") === true ? nameOf(at(doc, value, "BaseFont")) : null;
    return name !== null && /[\u0080-\u00ff]/u.test(name) ? [name] : [];
  });
  const isUtf8 = (name: string): boolean => decodeUtf8(Uint8Array.from(name, (c) => c.charCodeAt(0))) !== null;
  return { utf8: new Set(names.filter(isUtf8)), older: new Set(names.filter((n) => !isUtf8(n))) };
}

/** The pages whose words show as other letters since the names were written anew, and what is said of them. */
export function facesMisnamed(was: PdfRead, now: PdfRead, before: (p: PageModel) => PageModel | undefined): { readonly pages: ReadonlySet<PageModel>; readonly findings: readonly Finding[] } {
  const on = now.model.pages.flatMap((page) => {
    const old = before(page);
    const met = old === undefined ? null : otherLetters(page, old);
    return met === null ? [] : [{ page, ...met }];
  });
  const [first] = on;
  if (first === undefined) return { pages: new Set(), findings: [] };
  const [names, had] = [farNames(now.doc), farNames(was.doc)];
  if (![...had.older].some((n) => !names.older.has(n)) || ![...names.utf8].some((n) => !had.utf8.has(n))) return { pages: new Set(), findings: [] };
  const pages = on.map(({ page }) => pageName(now.model, page));
  return {
    pages: new Set(on.map(({ page }) => page)),
    findings: [
      {
        key: "faces misnamed",
        at: pages.length === 1 ? (pages[0] ?? "the file") : "the file",
        seen: `words show as other letters in Chrome${pages.length === 1 ? "" : ` (${some(pages)})`}, "${cut(first.now.text, 24)}" for "${cut(first.was.text, 24)}": their typeface is not in the file, only its name, and that name was written again in another encoding, as pypdf does on every save`,
        fix: "Make the change with PyMuPDF (`pymupdf.open(old_name)`), which leaves such names as they are",
        rank: 1,
      },
    ],
  };
}
