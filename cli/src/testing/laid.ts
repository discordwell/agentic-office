// Pages drawn of a Word folder's lines, laid on them with no converter: the texts of body.md and what each page draws.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { placed } from "../page-ends.ts";
import { bodyFeetOf, bodyLinesIn, bodyLinesOf, bodyStepsOf, wordPages, type PageText } from "../page-lines.ts";
import type { Laid } from "../page-note.ts";
import { written } from "./files.ts";

/** An A4 page is this high, its first line's foot this far down it, each next one a step under. */
const [HIGH, FIRST, STEP] = [842, 84, 20];
const END = "[A4 portrait · margins 72 pt] ⟦end of the document⟧";

/** The lines of body.md, each under a name of its place: the third is {line03}. */
export const bodyOf = (lines: readonly string[]): string =>
  [...lines.map((l, k) => `{line${String(k + 1).padStart(2, "0")}} ${l}`), END].join("\n");

/** Pages that draw these lines; "" leaves a line's room, and a line that starts with "\v" stands at the page's foot. */
export const drawn = (pages: readonly (readonly string[])[]): PageText[] =>
  pages.map((lines, i) => {
    const at = lines.flatMap((words, k) => (words === "" ? [] : [{ words: words.replace("\v", ""), foot: words.startsWith("\v") ? HIGH - 40 : FIRST + STEP * k }]));
    return { page: i + 1, high: HIGH, lines: at.map((l) => l.words), feet: at.map((l) => l.foot / HIGH), tops: at.map((l) => (l.foot - 12) / HIGH) };
  });

export function laidOn(lines: readonly string[], pages: readonly (readonly string[])[]): Laid {
  const [body, laid] = [bodyLinesIn([bodyOf(lines)]), drawn(pages)];
  return { pages: laid, lines: body, placing: placed(laid, body, []) };
}

/** What `ao look` says of the ends of such pages. */
export function lookedAt(lines: readonly string[], pages: readonly (readonly string[])[]): readonly string[] {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Plan.docx.ao");
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, "body.md"), bodyOf(lines));
  const laid = drawn(pages);
  return wordPages(bodyLinesOf(laid), laid.map((p) => p.page), folder, bodyFeetOf(laid), bodyStepsOf(laid), [], laid).breaks;
}
