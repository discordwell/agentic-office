// What ao says of a workbook, as a sentence for a program. Its words are written for an agent with the workbook's folder
// open, who has files of lines to write, a next save to make and a person to tell. A call has none of these.
const IN_A_CALL: readonly (readonly [RegExp, string])[] = [
  [/\bnone of this folder's line forms \(a cell, a range, a row, a note, a link, an insert, a delete or a sort\)/gu, "no line of a sheet: a cell is written `B7: 12`, a row as `read` gives it, a new row `+ | …`"],
  [/ \(lines? \d+(?:(?:, | and | to )\d+)*\)/gu, ""],
  [/, so write the line again in the workbook laid out anew if that is the cell you meant, or keep the row/gu, ": name that cell in a later call if it is the one you mean, or keep the row"],
  [/\bonce the delete is written\b/gu, "then"],
  [/, in charts\.md\b/gu, ""],
  [/ line in (?:format|charts|book)\.md\b/gu, " line"],
  [/\bon its sheet's `widths` line\b/gu, "on the sheet's `widths` line"],
  [/: ao writes nothing on this sheet$/gu, ": only the cells its owner left open are written"],
  [/\ba save again\b/gu, "another call"],
  [/\bfix them and save again\b/gu, "mend them and call again"],
  [/\band save again\b/gu, "and call again"],
  [/\bthis save\b/gu, "this call"],
  [/\ba save\b/gu, "a call"],
  [/\b(?:the|The) save\b/gu, "ao"],
  [/\bthe folder\b/gu, "the workbook"],
  [/ in (?:format|charts|book|names)\.md\b/gu, ""],
  [/\b(?:format|charts|book|names)\.md\b/gu, "the workbook"],
];

/** A sentence of ao's words. */
export function sentence(words: string): string {
  const said = IN_A_CALL.reduce((t, [from, to]) => t.replace(from, to), words);
  return `${said.charAt(0).toUpperCase()}${said.slice(1)}${/[.!?]$/u.test(said) ? "" : "."}`;
}
