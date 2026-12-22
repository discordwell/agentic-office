// The receipt's list of the lines a save left in the folder as the agent wrote them, once the save is done: with the
// turned ↳ lines it held (turned-beside.ts), and each line named where the folder has it at the end, since what ao
// writes in the file after the save's own changes, as the new lines of a contents list, moves the lines under it.
import { lineNumbers } from "@agentic-office/service/ao";
import { saidNow } from "@agentic-office/service/folder";

const NOT_WRITTEN = "Not written, and left in your files as you wrote them:";

/** The receipt's lines before that list's rows, the rows, and the lines after them; null for a receipt without it. */
function rowsOf(receipt: string): readonly [string[], string[], string[]] | null {
  const lines = receipt.split("\n");
  const head = lines.indexOf(NOT_WRITTEN) + 1;
  if (head === 0) return null;
  let end = head;
  while (/^(?:- | {2})/u.test(lines[end] ?? "")) end++;
  return [lines.slice(0, head), lines.slice(head, end), lines.slice(end)];
}

/** The receipt with the held lines at the end of that list, or under its heading. */
export function withHeld(receipt: string, turned: readonly string[]): string {
  if (turned.length === 0) return receipt;
  const [before, rows, after] = rowsOf(receipt) ?? [[receipt, NOT_WRITTEN], [], []];
  return [...before, ...rows, ...turned, ...after].join("\n");
}

/** The receipt, written when the folder's files read `then`, with that list's lines at their numbers in `now`. */
export function withLinesNow(
  receipt: string,
  then: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string {
  const parts = rowsOf(receipt);
  if (parts === null) return receipt;
  const numbers = new Map(
    [...then].flatMap(([file, text]) => {
      const is = now.get(file);
      return is === undefined || is === text ? [] : [[file, lineNumbers(text, is)] as const];
    }),
  );
  const [before, rows, after] = parts;
  const moved = rows.map((row) => {
    const file = /^- (\S+\.md) /u.exec(row)?.[1];
    return file === undefined
      ? row
      : saidNow(row, file, (at) => ({ ...at, line: numbers.get(at.file)?.get(at.line) ?? at.line }));
  });
  return [...before, ...moved, ...after].join("\n");
}
