// The size a line's number is drawn in, as "number 14 pt" in its [ ]: its paragraph's mark draws the number, and may
// state another size than the words after it have.

const NUMBER = /^number (\d+(?:\.\d+)?) pt$/u;

/** The points a "number 14 pt" says; null for any other word. */
export function numberSize(word: string): number | null {
  const m = NUMBER.exec(word);
  return m === null ? null : Number(m[1]);
}

/** A number's size as its line's word. */
export const numberWord = (size: number): string => `number ${size} pt`;
