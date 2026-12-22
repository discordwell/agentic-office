// The words of a table's cells as states, read alike in a Word table, a sheet and a deck's table (states/index.ts).

/** A cell's words as a state: its folder's bold marks, a symbol before or after them and their case left out. */
export const wordOf = (text: string): string => {
  const words = text.replace(/\*+/gu, "").trim();
  const bare = words.replace(/^[\p{So}\uFE0F\s]+|[\p{So}\uFE0F\s]+$/gu, "");
  return (bare === "" ? words : bare).toLowerCase();
};

/** A figure, a date or a share: its colour says how much, which another figure's cannot. */
export const isFigure = (word: string): boolean => /^[^\p{L}]*\d/u.test(word);

/** Whether a cell's new words hold its old ones whole: "Amber, late" says still what "Amber" did. */
export const holds = (words: string, word: string): boolean =>
  word !== "" && ` ${words.replace(/[^\p{L}\p{N}]+/gu, " ")} `.includes(` ${word} `);

/** One body cell: its word (wordOf), its own fill and its words' own colour, "" for none, and their whole look as a key. */
export interface StateCell {
  readonly word: string;
  readonly fill: string;
  readonly ink: string;
  readonly words: string;
}
