// What ao says of a workbook, as a sentence for a program. Its words are written for an agent with the workbook's folder
// open, who has files of lines to write, a next save to make and a person to tell. A call has none of these.
import type { RefusalReason } from "@agentic-office/contracts";
import { whyNot } from "@agentic-office/service/ao/xlsx";
import { MAX_ROWS } from "@agentic-office/types";
import { faultSaid } from "../said.ts";

const IN_A_CALL: readonly (readonly [RegExp, string])[] = [
  [/\bnone of this folder's line forms \(a cell, a range, a row, a note, a link, an insert, a delete or a sort\)/gu, "no line of a sheet: a cell is written `B7: 12`, a row as `read` gives it, a new row `+ | …`"],
  [/^line \d+ writes (\S+) too; give each cell one line$/gu, "another edit of the call writes $1 too: give each cell one edit"],
  [/^a second line for (\S+): only the first is read$/gu, "another edit of the call writes $1 too: give each cell one edit"],
  [/\. The line stays at the end of the sheet's file$/gu, ""],
  [/^IronCalc computes no data table$/gu, "it is a cell of a what-if table, which ao does not work out"],
  [/^IronCalc lacks (\S+)$/gu, "ao does not work out $1"],
  [/^the engine disagreed with Excel's saved value when the file opened$/gu, "this formula comes to another value here than the program that saved the file gave it, so no new one is given"],
  [/^the engine (?:does not compute it|gave (?:#\S+|it no value))$/gu, "ao does not work it out"],
  [/\bIronCalc\b/gu, "ao"],
  [/: a leading ' keeps it as text$/gu, ""],
  [/, save, and then /gu, " in a call of its own, and then "],
  [/ \(lines? \d+(?:(?:, | and | to )\d+)*\)/gu, ""],
  [/, so write the line again in the workbook laid out anew if that is the cell you meant, or keep the row/gu, ": name that cell in a later call if it is the one you mean, or keep the row"],
  [/\bonce the delete is written\b/gu, "then"],
  [/<\w+> on (.+), which no reference holder rewrites, and ao cannot move it: (\w+) move none of the cells it reads/gu, "Objects or buttons on $1 stand where this would move them, which ao cannot do: rows or columns put in from $2 on move none of them"],
  [/<\w+> on (.+), which no reference holder rewrites, and ao cannot move it/gu, "$1 holds objects or buttons that do not say where they stand, so that ao can neither move them nor put rows or columns in"],
  [/^ole on /giu, "an object on "],
  [/^control on /giu, "a button or box on "],
  [/: (\w+) move none of the cells it reads/gu, ": rows or columns put in from $1 on do not reach it"],
  [/: leave the line as it was/gu, ": leave it as it is"],
  [/: write that formula anew and save, then this line/gu, ": write that formula anew in a call of its own first, then this edit"],
  [/, and save, then this line/gu, ", in a call of its own first, then this edit"],
  [/; names\.md lists them/gu, ""],
  [/ on the look line of its range in format\.md makes one, in the same save too/gu, " on a line of the sheet's looks makes one, in the same call too"],
  [/, in charts\.md\b/gu, ""],
  [/ line in (?:format|charts|book)\.md\b/gu, " line"],
  [/\bon its sheet's `widths` line\b/gu, "on the sheet's `widths` line"],
  [/: ao writes nothing on this sheet$/gu, ": only the cells its owner left open are written"],
  [/\bfix them and save again\b/gu, "mend them and call again"],
  [/\ba save again\b/gu, "another call"],
  [/\band save again\b/gu, "and call again"],
  [/\bsave again to write it\b/gu, "write it in a later call"],
  [/\bthis save\b/gu, "this call"],
  [/\b(?:the same|one) save\b/gu, "one call"],
  [/\ba save\b/gu, "a call"],
  [/\b(?:the|The) save\b/gu, "ao"],
  [/\bthis folder\b/gu, "the workbook"],
  [/\bthe folder\b/gu, "the workbook"],
  [/ in (?:format|charts|book|names)\.md\b/gu, ""],
  [/\b(?:format|charts|book|names)\.md\b/gu, "the workbook"],
];

/** A sentence of ao's words. */
export function sentence(words: string): string {
  const said = IN_A_CALL.reduce((t, [from, to]) => t.replace(from, to), words);
  // A name that a sentence begins with stays as it is written.
  const start = /^(?:'|ao\b|[^\s]*[!_\d])/u.test(said) ? said.charAt(0) : said.charAt(0).toUpperCase();
  return `${start}${said.slice(1)}${/[.!?]$/u.test(said) ? "" : "."}`;
}

type ReadOnly = Extract<RefusalReason, { readonly code: "read_only_cell" }>;
const READ_ONLY: { readonly [K in ReadOnly["why"]]: (r: ReadOnly) => string } = {
  pivot: (r) => `${r.at} is a cell of a pivot table, which Excel works out from the list it counts${r.owner === r.at ? "" : `, ${r.owner}`}: change that list.`,
  spill: (r) => `${r.at} shows a result of the formula over ${r.owner}: change the formula in its first cell, or write outside it.`,
  array: (r) => `${r.at} is a part of the array formula over ${r.owner}, which is written or emptied whole: name all of its cells in one edit.`,
  data_table: (r) => `${r.at} is a cell of the what-if table over ${r.owner}, which Excel works out: change the cells it reads.`,
  table_header: (r) => `${r.at} heads a column of the table ${r.owner}: a heading is written as a value, not filled with a formula.`,
  table_totals: (r) => `${r.at} is in the totals row of the table ${r.owner}, under a column with no total: write a formula there, as =SUBTOTAL(109,${r.owner}[…]).`,
  rich_value: (r) => `${r.at} holds a value of Excel's own kind, such as a picture or a stock, which is kept as it is: write another cell.`,
};

/** Why the core refused an edit; `typed`: the formula it types and its cells. */
export function refusalSaid(r: RefusalReason, typed?: { readonly formula: string; readonly at: string }): string {
  switch (r.code) {
    case "core_fault":
      return faultSaid(r.id);
    case "would_break_references": {
      // A table that would lose its headings or all its rows is no matter of what reads it.
      const table = r.readers.map((x) => /^table (.+) at (\S+), (its header row|every data row|every column)$/u.exec(x.formula)).find((m) => m !== null);
      if (table !== undefined) return `The table ${table[1]}, ${table[2]}, would lose ${table[3]} and stand all the same, which no Excel table does: ${table[3] === "its header row" ? "take all its rows out with that one, or leave it" : "leave one of its rows and empty that, or take its header row out too"}.`;
      return `${sentence(whyNot(r).replace(/\. Change those formulas first$/u, ""))} Change those formulas first, or give the edit \`breaks: true\`: it is done then, and they have #REF! where they named what goes.`;
    }
    case "read_only_cell":
      return READ_ONLY[r.why](r);
    case "protected_sheet":
      return r.free === undefined
        ? `The sheet ${r.sheet} is protected, and its owner left no cell open: turn Protect Sheet off in Excel first.`
        : `The sheet ${r.sheet} is protected: only the values of the cells its owner left open are written, ${r.free.join(", ")}${(r.more ?? 0) > 0 ? ` and ${r.more ?? 0} more places` : ""}.`;
    case "formula_invalid":
      return r.problem === "fills_whole_lines"
        ? `${r.formula} would fill as many cells as a whole column or row has: name the cells that hold something, as A2:A500 in the place of A:A.`
        : sentence(whyNot(r, typed));
    case "unsupported_in_v1":
      return r.capability === "strict_write"
        ? "The workbook is a Strict one, which is read and not written here: saved in Excel as an ordinary .xlsx it is."
        : r.capability === "dynamic_array_write" && typed?.at.includes(":") === true
          ? `The answer of ${typed.formula} fills several cells by itself: write it in the first of them alone, as { cell, formula }.`
          : sentence(whyNot(r, typed));
    case "limit_exceeded":
      return r.max === MAX_ROWS
        ? `Something stands in the sheet's last rows, up to row ${MAX_ROWS.toLocaleString("en-US")}, and would go past its end: empty those rows first, or write the new ones where there is room.`
        : sentence(whyNot(r, typed));
    default:
      return sentence(whyNot(r, typed));
  }
}
