// The one line a new file's body.md holds, empty, left as it was with the document's words typed under it: it would
// stand over the title as an empty paragraph, a blank line at the head of the page that nobody asked for. A save reads
// the first line under it as that line, so its words take the empty paragraph's place.
type Files = ReadonlyMap<string, string>;

const BODY = "body.md";
/** A line of an anchor alone: an empty paragraph with no look of its own. */
const EMPTY = /^\{[0-9a-z]{6}\}$/u;
const END = /⟦end of the document⟧/u;
/** A line that is another's, a table's row, or one that starts with what no paragraph of words is. */
const NO_WORDS = /^(?:\{[0-9a-z]{6}\}|\||(?:\[[^\]]*\] ?)?⟦|↳)/u;

/** The lines of a file that say something, each with its place. */
const linesIn = (text: string): { readonly k: number; readonly line: string }[] =>
  text.split("\n").flatMap((l, k) => (l.trim() === "" ? [] : [{ k, line: l.trim() }]));

/**
 * `now`'s body.md as a save reads it where the file held one empty line and that line still stands, alone, right over
 * new ones: the words of the first new line on it, or, where that one is a table's, the empty line taken out. Every
 * other line keeps its number. An empty map for any other save.
 */
export function overEmptyLine(base: Files, now: Files): Files {
  const text = now.get(BODY);
  const [only, end, ...rest] = linesIn(base.get(BODY) ?? "");
  if (text === undefined || only === undefined || !EMPTY.test(only.line)) return new Map();
  if (end === undefined || !END.test(end.line) || rest.length > 0) return new Map();
  const [first, next] = linesIn(text);
  if (first?.line !== only.line || next === undefined || END.test(next.line)) return new Map();
  const lines = text.split("\n");
  lines[first.k] = "";
  if (!NO_WORDS.test(next.line)) lines[next.k] = `${first.line} ${next.line}`;
  return new Map([[BODY, lines.join("\n")]]);
}
