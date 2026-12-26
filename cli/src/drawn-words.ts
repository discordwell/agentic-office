// What a page draws of a line of the folder: its words apart from its marks and objects, and whether it draws a
// picture, is set as a heading, or leaves a place to write by hand.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { norm } from "./page-lines.ts";

export interface DrawnOf {
  /** Its words in small letters: an object's own words in its ⟦ ⟧ are none. */
  readonly words: readonly string[];
  /** It holds a picture or another object, which no word tells the place of. */
  readonly object?: true;
  /** A row's cells, each its words; none for any other line. */
  readonly cells?: readonly string[];
  /** All of it is bold, a few words with no full stop, as a heading made by hand is. */
  readonly bold?: true;
  /** It ends as a sentence does. */
  readonly sentence?: true;
  /** It leaves a place to write: a rule, an empty cell, or a label with nothing after its colon. */
  readonly blank?: true;
}

/** A field's or a form field's words as a page shows them, which its token quotes. */
const SHOWN = /⟦(?:field [^:⟧]*: |control )"([^"⟧]*)"⟧/gu;
/** A token that draws nothing, or words the line's other text does not hold. */
const UNDRAWN =
  /⟦(?:table|section break|page break|column break|field|control|check box|text box)\b[^⟧]*⟧/gu;

const wordsOf = (rest: string): string[] =>
  norm(
    rest
      .replace(SHOWN, "$1")
      .replace(/⟦[^⟧]*⟧|⟨merged above⟩|\[\^[^\]]*\]/gu, " ")
      .replace(/\](?:\{[^}]*\}|\([^)]*\))/gu, "]")
      .replace(/<\/?[a-z]+>/gu, ""),
  )
    .split(" ")
    .filter((w) => w !== "");

/** A bold line of at most this many words can be a heading made by hand. */
const HEADING_WORDS = 10;
const isBold = (rest: string, words: readonly string[]): boolean =>
  /^\*\*[^*]*[^*.;,]\*\*$/u.test(rest.trim()) && words.length > 0 && words.length <= HEADING_WORDS;

/** A rule to write on, or a label that ends the text it stands in. */
const RULED = /_{4,}|\.{8,}|:\s*$/u;
const isRuled = (words: string): boolean => RULED.test(words.replace(/\*\*/gu, ""));
const cellsOf = (row: string): string[] => row.split(/(?<!\\)\|/u).slice(1, -1);
const isBlank = (rest: string, row: boolean): boolean =>
  row
    ? cellsOf(rest).some((c) => c.trim() === "" || c.split("¶").some(isRuled))
    : isRuled(rest);

/** The end of a sentence, and of the looks and quotes round it. */
const STOP = /[.!?。！？][*_"'”’)»\]]*(?:<\/[a-z]+>)*$/u;

/** `rest`: the line after its anchor and its own [ ], a row's cells each without theirs. */
export function drawnOf(rest: string, row: boolean): DrawnOf {
  const words = wordsOf(rest);
  return {
    words,
    ...(rest.replace(UNDRAWN, "").includes("⟦") ? { object: true as const } : {}),
    ...(row ? { cells: cellsOf(rest).map((c) => wordsOf(c).join(" ")) } : {}),
    ...(!row && isBold(rest, words) ? { bold: true as const } : {}),
    ...(!row && words.length > 0 && STOP.test(rest.trim()) ? { sentence: true as const } : {}),
    ...(isBlank(rest, row) ? { blank: true as const } : {}),
  };
}

/** A field that counts pages and holds no number, as a script writes it: a page draws one there all the same. */
const UNCOUNTED = /⟦field (?:PAGE|NUMPAGES|SECTIONPAGES)\b[^⟧"]*(?:"")?⟧/giu;

/** The words of the file's headers and footers, a line each, as the folder's header-footer.md shows them. */
export function marginLines(folder: string): string[] {
  const path = join(folder, "header-footer.md");
  return existsSync(path) ? marginLinesIn(readFileSync(path, "utf8")) : [];
}

export const marginLinesIn = (text: string): string[] =>
  text.split("\n").flatMap((l) => {
    const m = /^\{[0-9a-z]{6}\} ?(?:\[[^\]]*\] )?(.*)$/u.exec(l);
    const words = m === null ? [] : wordsOf((m[1] ?? "").replace(UNCOUNTED, " 1 "));
    return words.length === 0 ? [] : [words.join(" ")];
  });
