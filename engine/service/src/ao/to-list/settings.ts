// What a person says of a workbook after its name to have one of its sheets as a list, "book.xlsx · sheet Stock ·
// as shown": which sheet, which of its cells, and how the list writes them.
import { parseA1, type Area } from "@agentic-office/types";
import type { DecimalMark } from "../from-list/settings.ts";
import type { Separator } from "../from-list/rows.ts";

export interface SheetAsk {
  /** The sheet by its name, or null for the only one that holds values. */
  readonly sheet: string | null;
  /** The cells the list takes, or null for all that hold a value. */
  readonly cells: Area | null;
  /** Each value as its cell shows it, £4.50, and not in full and plain, 4.5. */
  readonly shown: boolean;
  /** Rows and columns hidden in the sheet are left out. */
  readonly withoutHidden: boolean;
  readonly separator: Separator | null;
  readonly decimal: DecimalMark;
}

const WORDS: Readonly<Record<string, Partial<SheetAsk>>> = {
  "as shown": { shown: true },
  "without hidden": { withoutHidden: true },
  comma: { separator: "comma" },
  semicolon: { separator: "semicolon" },
  tab: { separator: "tab" },
  bar: { separator: "bar" },
  "decimal comma": { decimal: "comma" },
};
const FORMS = ["sheet <name>", "cells A4:F40", ...Object.keys(WORDS)].join(" · ");
const START: SheetAsk = { sheet: null, cells: null, shown: false, withoutHidden: false, separator: null, decimal: "point" };

/** One part between two ·, or null for words that are no setting. A sheet's name may stand in quotes. */
function partOf(part: string): Partial<SheetAsk> | null {
  const sheet = /^sheets?\s+(?:"(.+)"|(.+))$/iu.exec(part);
  if (sheet !== null) return { sheet: sheet[1] ?? sheet[2] ?? "" };
  const cells = /^cells\s+(.+)$/iu.exec(part);
  if (cells !== null) {
    const read = parseA1(cells[1] ?? "");
    return read.ok ? { cells: read.range, ...(read.sheet === null ? {} : { sheet: read.sheet }) } : null;
  }
  const word = part.toLowerCase();
  return Object.hasOwn(WORDS, word) ? (WORDS[word] ?? null) : null;
}

/** The settings, or the words that are none and those that are. */
export function readSheetAsk(words: string): SheetAsk | { readonly why: string } {
  const parts = (words.match(/(?:"[^"]*"|[^·"]|")+/gu) ?? []).map((p) => p.trim()).filter((p) => p !== "");
  let ask = START;
  for (const part of parts) {
    const more = partOf(part);
    if (more === null) return { why: `"${part}" is no setting of a list made of a sheet. After the workbook's name and a · write one or more of: ${FORMS}` };
    ask = { ...ask, ...more };
  }
  return ask;
}
