// A page field a header or footer line types, made new as Word inserts a page number: a complex field of
// PAGE or NUMPAGES whose stored result is the number its token gives, so a viewer that does not count the pages again
// shows that number. Each of its runs takes the look of the words around it, as Word gives a field typed among them.
import type { StoryScope } from "@agentic-office/types";

/** A page field's token as the folder shows one: its name and its stored result. */
const PAGE_FIELD = /^⟦field (PAGE|NUMPAGES): "(\d{1,6})"⟧$/u;

/** Word draws a page's own number only in a header or footer. */
export const holdsPageFields = (scope: StoryScope): boolean => /^(hdr|ftr)\d+$/u.test(scope);

/** The name and stored result a page field's token gives; null for any other token. */
export function pageFieldOf(
  token: string,
): { readonly name: string; readonly result: string } | null {
  const m = PAGE_FIELD.exec(token);
  return m === null ? null : { name: m[1] ?? "PAGE", result: m[2] ?? "1" };
}

/** A run as `write` writes one, with its text element in place of `inner`. */
function runOf(write: (words: string) => string, inner: (prefix: string) => string): string {
  const run = write("0");
  const prefix = /^<([\w.-]+:)?r[\s>]/u.exec(run)?.[1] ?? "";
  return run.replace(/<([\w.-]+:)?t(?:\s[^>]*)?>0<\/([\w.-]+:)?t>/u, inner(prefix));
}

/** A new page field's markup: begin, its code, separate, its stored result and end, each a run as `write` writes. */
export const newPageField =
  (name: string, result: string) =>
  (write: (words: string) => string): string => {
    const mark = (type: string): string =>
      runOf(write, (p) => `<${p}fldChar ${p}fldCharType="${type}"/>`);
    const code = runOf(
      write,
      (p) => `<${p}instrText xml:space="preserve"> ${name} </${p}instrText>`,
    );
    return `${mark("begin")}${code}${mark("separate")}${write(result)}${mark("end")}`;
  };
