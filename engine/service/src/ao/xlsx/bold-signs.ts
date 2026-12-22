// Markdown's signs for bold typed in a cell, `**Total**`: a cell of Excel holds its words and has one look, so the words
// go in the cell and bold on it, where the signs would stand in the cell. Signs round a part of its words, and those in
// a row the save puts in, only go. One a cell held already, or typed after a leading ', is text.
import type { ValueInput } from "@agentic-office/types";
import type { SheetEdit, TypedCell } from "./edits.ts";
import { typedPlain } from "./text.ts";

const SIGNS = /\*\*(?=\S)([^*]+)(?<=\S)\*\*/gu;
const WHOLE = /^\*\*(?=\S)[^*]+(?<=\S)\*\*$/u;

const isSigned = (x: ValueInput, before: string): x is string =>
  typeof x === "string" && !x.startsWith("=") && x.search(SIGNS) >= 0 && !before.includes("**");
const plain = (x: string): ValueInput => {
  const words = x.replace(SIGNS, "$1");
  const t = typedPlain(words);
  return t.kind === "value" ? t.value : words;
};

export interface BoldRead {
  readonly edits: SheetEdit[];
  readonly notes: readonly string[];
}

/** The edits with such signs off the cells' words, the cells whose words all stood in them made bold, and what is said of it. */
export function boldSigns(edits: readonly SheetEdit[]): BoldRead {
  const [bold, only]: [string[], string[]] = [[], []];
  const read = edits.flatMap((e): SheetEdit[] => {
    if (e.kind === "insert" && e.typed !== undefined) {
      if (!e.typed.some((row) => Object.values(row).some((x) => isSigned(x.value, "")))) return [e];
      only.push(`${e.sheet}!${e.after + 1}`);
      const typed = e.typed.map((row): Record<string, TypedCell> =>
        Object.fromEntries(Object.entries(row).map(([col, x]) => [col, isSigned(x.value, "") ? { value: plain(x.value), text: x.text.replace(SIGNS, "$1") } : x])),
      );
      return [{ ...e, typed, values: typed.map((row) => Object.fromEntries(Object.entries(row).map(([col, x]) => [col, x.value]))) }];
    }
    if (e.kind !== "set" || !isSigned(e.value, e.from.before)) return [e];
    const words = { ...e, value: plain(e.value) };
    const whole = WHOLE.test(e.value) && e.under === undefined;
    (whole ? bold : only).push(`${e.sheet}!${e.at}`);
    return whole ? [words, { kind: "look", sheet: e.sheet, target: { range: e.at, bold: true }, from: { ...e.from, before: "", after: `${e.at}: bold` } }] : [words];
  });
  const first = (at: readonly string[]): string => `${at[0] ?? ""}${at.length === 1 ? "" : ` and ${at.length - 1} more cell${at.length === 2 ? "" : "s"}`}`;
  return {
    edits: read,
    notes: [
      ...(bold.length === 0 ? [] : [`${first(bold)}: \`**words**\` read as the words, the cell bold: a cell's look is a line of format.md, \`A1: bold\``]),
      ...(only.length === 0 ? [] : [`${first(only)}: the ** round words left out, as they would stand in the cell: a cell has one look, a line of format.md, \`A1: bold\``]),
    ],
  };
}
