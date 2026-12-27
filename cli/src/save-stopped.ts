// What a command says of a save that stopped on a fault, ao's own or the machine's: one line with the lines it was
// writing, how the file stands and the error, and never the error's stack, which says nothing to who edits a document.
const MOST = 300;

/** The lines a save was writing, as words, and how many they are. */
export interface Lines {
  readonly named: string;
  readonly count: number;
}
const WRITING = new WeakMap<Error, Lines>();

/** The error in one line: its kind where it says one, and its words. */
export function inOneLine(error: unknown): string {
  const words = error instanceof Error ? `${error.name === "Error" ? "" : `${error.name}: `}${error.message}` : String(error);
  const line = words.replace(/\s+/gu, " ").trim();
  return line.length > MOST ? `${line.slice(0, MOST - 1)}…` : line;
}

/** `work`, which writes `lines`: a fault that stops it is told with them, but the machine's, a full disk, is not theirs. */
export async function writing<T>(lines: () => Lines, work: () => Promise<T>): Promise<T> {
  try {
    return await work();
  } catch (error) {
    if (error instanceof Error && !("code" in error) && !WRITING.has(error)) WRITING.set(error, lines());
    throw error;
  }
}

/** How the file stands after the save: as it was, or with what the save wrote where that could not be taken back. */
type Stands = "not written" | "put back" | { readonly left: unknown };

function stands(name: string, how: Stands): string {
  if (how === "not written")
    return `so nothing is written: ${name} is as it was, and your edits are still in the folder, unsaved`;
  if (how === "put back")
    return `so ${name} and its folder are put back as they were before the save: your edits are still in the folder, unsaved`;
  return `and ${name} and its folder could not be put back as they were before the save (${inOneLine(how.left)}): open ${name} and look at it before you go on`;
}

const next = (lines: Lines | undefined): string => {
  if (lines === undefined) return "";
  return lines.count === 1
    ? " Take that line out, or word it another way, and save again: the others then go in."
    : " Save those lines a few at a time: all but the one it stops on then go in.";
};

/** A save that stopped on a fault: its message is the command's whole answer. */
export class SaveStopped extends Error {
  constructor(name: string, cause: unknown, how: Stands) {
    const lines = cause instanceof Error ? WRITING.get(cause) : undefined;
    const when = [
      ...(how === "not written" ? [] : ["after it wrote the file"]),
      ...(lines === undefined ? [] : [`while it wrote ${lines.named}`]),
    ];
    super(
      `The save of ${name} stopped on an error${when.map((x) => ` ${x}`).join(",")}, ${stands(name, how)}.${next(lines)} The error: ${inOneLine(cause)}`,
      { cause },
    );
  }
}

/** What a command prints for the fault that ended it: a save's in one line, any other's with its stack. */
export function faultSaid(verb: string | undefined, error: unknown): string {
  if (error instanceof SaveStopped) return error.message;
  if (verb === "save") return `the save stopped on an error: ${inOneLine(error)}`;
  return error instanceof Error ? (error.stack ?? error.message) : String(error);
}
