// One --from as a person writes it: a file, and after a · what they say of it.
import { existsSync } from "node:fs";

/** `pages 1-2 of "form.pdf"`, as a PDF's page-order.md brings pages in, its file quoted or not. */
const PAGES_OF = /^(all|pages?\s[^"·]+?)\s+of\s+(?:"([^"]+)"|([^"·]+?))\s*(?:·(.*))?$/isu;

/**
 * "talk.pptx · 3 slides a page": the file's path and the words after it, "form.pdf · pages 1-2" in either order; a
 * file of that whole name is the file.
 */
export function splitFrom(arg: string): { readonly path: string; readonly words: string } {
  if (existsSync(arg)) return { path: arg, words: "" };
  const of = PAGES_OF.exec(arg.trim());
  if (of !== null) {
    const words = [of[1]?.toLowerCase() === "all" ? "" : of[1], of[4]].filter((w) => w !== undefined && w !== "");
    return { path: of[2] ?? of[3] ?? "", words: words.join(" ·") };
  }
  const at = arg.indexOf("·");
  return at < 0 ? { path: arg, words: "" } : { path: arg.slice(0, at).trim(), words: arg.slice(at + 1) };
}

/** An argument as a shell takes it whole: in double quotes, or in single ones where it holds a sign they would read. */
export const quotedArg = (arg: string): string => (/["$`\\!]/u.test(arg) ? `'${arg.replaceAll("'", "'\\''")}'` : `"${arg}"`);

/** For a Word file, made of a whole PDF, where `arg` asks some of its pages: the line that makes a PDF of those; null for none. */
export function partFirst(arg: string): string | null {
  const { path, words } = splitFrom(arg);
  if (!/\.pdf$/iu.test(path) || !/(?:^|·)\s*pages?\s/iu.test(words)) return null;
  const part = `${path.replace(/\.pdf$/iu, "")} part.pdf`;
  return `a Word file is made of a whole PDF: first ao new ${quotedArg(part)} --from ${quotedArg(`${path} · ${words.trim()}`)}, then --from ${quotedArg(part)}`;
}

/** Why `ao new` takes no --pages, with the line that takes those pages of its sources. */
export const pagesFlag = (file: string, from: readonly string[], pages: string): string =>
  `ao: new takes the pages of a file after its name: ao new ${quotedArg(file)} --from ${(from.length === 0 ? ["<file>.pdf"] : from).map((f) => quotedArg(`${f} · pages ${pages}`)).join(" ")}`;
