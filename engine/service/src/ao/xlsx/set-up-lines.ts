// How a sheet shows and prints typed on a line of its own in book.md, `freeze row 1` or `Boats: landscape`, where the
// file has a line a sheet and the words go at its end: they are put on the line of the sheet they name, of the
// workbook's only sheet, or of the sheet whose line they stand under. A line of a file's own name is that sheet's.
import { bookWords, setsUp, withBookWords } from "./book-lines.ts";

const NUMBERED = /^\d+\.\s+/u;
const nameOn = (line: string): string => (line.replace(NUMBERED, "").split(" · ")[0] ?? "").trim();

/** Words of a sheet's line as the folder writes them, parted by commas too; null for text that is none. */
function wordsOf(text: string): string | null {
  if (setsUp(text)) return bookWords(text);
  const parts = text.split(/, (?=\D)/u).map(bookWords);
  return parts.length > 1 && parts.every((p) => p !== null) ? parts.join(" · ") : null;
}

/** What a line with no sheet's number sets up, and the sheet it names, if any; null for one that sets up nothing. */
export function setUpTyped(line: string): { readonly sheet: string | null; readonly words: string } | null {
  const t = line.trim().replace(/^[-*•] +/u, "");
  if (NUMBERED.test(t) || t.startsWith("#")) return null;
  const alone = wordsOf(t);
  if (alone !== null) return { sheet: null, words: alone };
  const frozen = /^freeze (.+) at ([A-Z]{1,3}\d+)$/iu.exec(t);
  const [, sheet = "", said = ""] = frozen === null ? (/^(.+?): +(\S.*)$/u.exec(t) ?? []) : [t, frozen[1], `frozen at ${frozen[2] ?? ""}`];
  const words = sheet === "" ? null : wordsOf(said);
  return words === null ? null : { sheet, words };
}

export interface SetUp {
  readonly line: number;
  readonly typed: string;
  readonly sheet: string;
}

/** book.md's lines with each such line's words on its sheet's own, and where each went; `isSheet`: a name with a file. */
export function setUpPut(lines: readonly string[], isSheet: (name: string) => boolean): { readonly lines: string[]; readonly put: SetUp[] } {
  const out = [...lines];
  const numbered = lines.flatMap((l, k) => (NUMBERED.test(l.trim()) ? [{ k, name: nameOn(l.trim()) }] : []));
  const last = numbered.at(-1)?.k ?? -1;
  const put: SetUp[] = [];
  for (const [k, typed] of lines.entries()) {
    const set = setUpTyped(typed);
    if (set === null || isSheet(typed.trim())) continue;
    const above = numbered.findLast((n) => n.k < k);
    const under = above !== undefined && (above.k < last || /^\s+\S/u.test(typed)) ? above : undefined;
    const to = set.sheet === null ? (numbered.length === 1 ? numbered[0] : under) : numbered.find((n) => n.name === set.sheet);
    if (to === undefined) continue;
    out[to.k] = withBookWords(out[to.k] ?? "", set.words);
    out[k] = "";
    put.push({ line: k + 1, typed: typed.trim(), sheet: to.name });
  }
  return { lines: out, put };
}
