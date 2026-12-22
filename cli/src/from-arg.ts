// One --from as a person writes it: a file, and after a · what they say of it.
import { existsSync } from "node:fs";

/** "talk.pptx · 3 slides a page": the file's path and the words after it; a file of that whole name is the file. */
export function splitFrom(arg: string): { readonly path: string; readonly words: string } {
  const at = arg.indexOf("·");
  return existsSync(arg) || at < 0
    ? { path: arg, words: "" }
    : { path: arg.slice(0, at).trim(), words: arg.slice(at + 1) };
}
