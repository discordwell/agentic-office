// A1 text for the generator. Its own, so a bug in the bench reader's a1.ts cannot reach both the file and its reading.

export function columnName(col: number): string {
  let s = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26))
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

export const cellName = (row: number, col: number): string => `${columnName(col)}${row}`;

/** "A1:C9", or "A1" when the range is one cell. */
export function rangeName(top: number, left: number, bottom: number, right: number): string {
  const tl = cellName(top, left);
  return top === bottom && left === right ? tl : `${tl}:${cellName(bottom, right)}`;
}
