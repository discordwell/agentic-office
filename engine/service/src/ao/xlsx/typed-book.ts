// A word of a sheet's line in book.md as the folder writes it, from the ways it is typed: `freeze row 1` and `freeze
// panes at A2` are `frozen at A2`, `print area A1:F40` is `prints only A1:F40`, `repeat row 1` is `prints row 1 atop each
// page`. A word of no such form is given back as it is: `freeze row 3` may keep three rows in view or start at the third.
import { columnLetters, columnNumber } from "@agentic-office/types";
import { OPENS } from "./book.ts";

const FREEZE = /^(?:freeze|frozen|freezes)(?: (?:the )?panes?)?(?: at(?= [A-Z]{1,3}\d+$))?:? /iu;
const ROWS = /^(?:the )?(?:(?:first|top) row|row 1|rows? 1 ?(?:to|-|–|:) ?(\d+))$/iu;
const COLUMNS = /^(?:the )?(?:first column|col(?:umn)? A|col(?:umn)?s? A ?(?:to|-|–|:) ?([A-Z]{1,3}))$/iu;
const AREA = /^(?:set )?print(?:s|ing)?[- ]?area:?(?: is| to)? (\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)$/iu;
const REPEATS = /^(?:repeats?|print titles?:?|prints?) (rows?|columns?) (\S+)(?: ?(?:to|-|–|:) ?(\S+))?(?: (?:at the top of|atop|on|at the left of|at) (?:each|every) page)?$/iu;

const OPEN = /^(?:(?:the )?(?:file |workbook |book )?opens? (?:here|first|on (?:this|it)(?: sheet| tab)?)|(?:the )?(?:active|opening)(?: sheet| tab)?)$/iu;

const WAY = /^prints? (?:in |on )?(landscape|portrait)$/iu;
const FIT = /^(?:prints? )?fit(?:s|ted)?(?: to)? (?:one|1) page wide$/iu;
const HEADED = /^(header|footer): ?([^"].*)$/iu;
/** `Page 1 of 3` in a page's own header or footer counts the pages. */
const COUNTED = /^page (?:\d+|#|x|n) of (?:\d+|#|y|n)$/iu;

/** A header or footer typed with no quotes: its text in the middle, but where it says a side with Excel's codes. */
function headed(which: string, said: string): string {
  const text = COUNTED.test(said) ? "&CPage &P of &N" : /&[LCR]/u.test(said) ? said : `&C${said.replaceAll("&", "&&")}`;
  return `${which.toLowerCase()} ${JSON.stringify(text)}`;
}

/** The first cell that scrolls under frozen rows and columns, `1` and `A` as `B2`; null for words that name neither. */
function frozenAt(said: string): string | null {
  let [row, col] = [1, 1];
  for (const part of said.split(/ and |, ?/iu)) {
    const [r, c] = [ROWS.exec(part), COLUMNS.exec(part)];
    if (r !== null) row = Number(r[1] ?? 1) + 1;
    else if (c !== null) col = columnNumber((c[1] ?? "A").toUpperCase()) + 1;
    else return null;
  }
  return `${columnLetters(col)}${row}`;
}

export function bookTyped(word: string): string {
  if (OPEN.test(word)) return OPENS;
  const freeze = FREEZE.exec(word);
  if (freeze !== null) {
    const said = word.slice(freeze[0].length).trim();
    const at = /^[A-Z]{1,3}\d+$/iu.test(said) ? said.toUpperCase() : frozenAt(said);
    return at === null ? word : `frozen at ${at}`;
  }
  const way = WAY.exec(word)?.[1];
  if (way !== undefined) return way.toLowerCase();
  if (FIT.test(word)) return "one page wide";
  const [, which = "", text = ""] = HEADED.exec(word) ?? [];
  if (which !== "") return headed(which, text);
  const area = AREA.exec(word)?.[1];
  if (area !== undefined) return `prints only ${area.replaceAll("$", "").toUpperCase()}`;
  const [, what = "", from = "", to = from] = REPEATS.exec(word) ?? [];
  if (/^row/iu.test(what) && /^\d+$/u.test(from) && /^\d+$/u.test(to))
    return from === to ? `prints row ${from} atop each page` : `prints rows ${from} to ${to} atop each page`;
  if (/^col/iu.test(what) && /^[A-Z]{1,3}$/iu.test(from) && /^[A-Z]{1,3}$/iu.test(to)) {
    const [a, z] = [from.toUpperCase(), to.toUpperCase()];
    return a === z ? `prints column ${a} at the left of each page` : `prints columns ${a} to ${z} at the left of each page`;
  }
  return word;
}
