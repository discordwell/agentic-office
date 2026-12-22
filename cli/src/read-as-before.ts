// A save that wrote nothing and found no fault says that no change was needed, true of an edit the file already holds
// in other words (12.8 pt written 4.5 mm). An edit no step of the save read looks the same from there, and was lost in
// that sentence, so each line the agent edited that reads again as before the save is named, with both readings. A
// line is known by its anchor, the body's last by ⟦end of the document⟧. styles.md is left out: its own step answers.
import { NONE_NEEDED } from "@agentic-office/service/ao";
import { STYLES_FILE } from "@agentic-office/service/folder";
import { differing } from "./layout.ts";

const ANCHORED = /^\{([0-9a-z]{6})\}\+? ?(.*)$/u;
const END = "⟦end of the document⟧";
const SHOWN = 10;

interface Known {
  readonly at: string;
  readonly text: string;
}

/** The folder's lines that can be known again, spaces read as one, a long one's {anchor}+ lines joined to it. */
function knownLines(files: ReadonlyMap<string, string>): Map<string, Known> {
  const out = new Map<string, Known>();
  for (const [path, text] of files) {
    if (path === STYLES_FILE) continue;
    text.split("\n").forEach((raw, k) => {
      const m = ANCHORED.exec(raw);
      const key = raw.endsWith(END) ? END : m?.[1];
      if (key === undefined) return;
      const words = (key === END ? raw : (m?.[2] ?? "")).trim().replace(/\s+/gu, " ");
      const had = out.get(key);
      out.set(key, had === undefined ? { at: `${path} line ${k + 1}`, text: words } : { ...had, text: `${had.text} ${words}` });
    });
  }
  return out;
}

/** What the agent wrote and what the line reads, each with "…" where the two agree. */
function readings(yours: string, theirs: string): string {
  if (theirs.replaceAll("…", "") === "") return `you wrote "${yours}", and it reads without that`;
  if (yours.replaceAll("…", "") === "") return `you took out "${theirs}", and it still reads so`;
  return `you wrote "${yours}", and it reads "${theirs}"`;
}

const NOTHING =
  "nothing was written, as the save found nothing in your edits that the file does not have. These lines read again as they did before it; where one was to change the document, it has not:";

/**
 * The receipt of a save, where it says that no change was needed, with each edited line that reads as before: `base`
 * the folder as the save's turn laid it out, `now` as the agent left it, `after` as laid out once the save was done.
 */
export function withReadAsBefore(
  receipt: string,
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  after: ReadonlyMap<string, string>,
): string {
  if (!receipt.includes(NONE_NEEDED)) return receipt;
  const [was, mine, is] = [knownLines(base), knownLines(now), knownLines(after)];
  const lines = [...mine].flatMap(([key, line]) => {
    const [before, left] = [was.get(key), is.get(key)];
    if (left === undefined || line.text === before?.text || left.text !== before?.text) return [];
    return [`- ${left.at}: ${readings(...differing(line.text, left.text))}.`];
  });
  if (lines.length === 0) return receipt;
  const more = lines.length - SHOWN;
  const said = [...lines.slice(0, SHOWN), ...(more > 0 ? [`- and ${more} more`] : [])];
  return receipt.replace(`${NONE_NEEDED}.`, [NOTHING, ...said].join("\n"));
}
