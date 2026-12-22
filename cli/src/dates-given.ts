// The texts that give the dates a save may write, as dates-said.ts reads them. For a Word save: the folder the save
// read, less ao's guide and the day each ↳ line stamps on a change of the session's own, which is the session's clock;
// each comment's and pending change's date, which Word shows beside it, but one the session's author made since the
// file was first read, whose date is that clock's. For every save: what the other files of the command's Claude Code
// session give (sessions.ts), so a date taken from the list a deck was made from is named by no receipt: a file's
// folder while it is open, and a Word file's, a workbook's and a deck's words read from the file once it is closed. ao
// keeps no record of a file the session did not open, save or undo. A file is unpacked for this only where a date is left
// that no text read before it gives, as a long session has many.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { wordGiven } from "@agentic-office/service/ao";
import { pathsOf } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { unsourcedDates, type Placed } from "./dates-said.ts";
import { deckWords } from "./deck/find.ts";
import { sessionFiles, sessionId } from "./sessions.ts";
import { bookTexts } from "./xlsx/dates.ts";
import { modelOf } from "./xlsx/layout.ts";

/**
 * "↳ your pending insertion, 2027-01-20": the stamp of a change of the session's own, as pendingLine writes it, its
 * decision word turned or not.
 */
const OWN_STAMP = /(↳ your (?:pending|accept|reject) [^,:\n]+), (?:\d{4}-\d{2}-\d{2}|no date)/gu;
/** A folder file's text without those stamps, which are the session's clock and no words of the agent's or the file's. */
export const unstamped = (text: string): string => text.replace(OWN_STAMP, "$1");
/** ao's guide, whose example dates no file gives. */
const GUIDE = "README.md";

/** A closed file's words; none of a PDF, which only an engine reads. */
function closedWords(file: string, self: string | null): string[] {
  const bytes = new Uint8Array(readFileSync(file));
  if (/\.docx$/iu.test(file)) return wordGiven(bytes, self);
  if (/\.pptx$/iu.test(file)) return deckWords(bytes);
  if (!/\.xls[xm]$/iu.test(file)) return [];
  const read = modelOf(bytes);
  return typeof read === "string" ? [] : bookTexts(read.model);
}

/** What another file of the session gives; nothing where ao cannot read it. */
function besideGiven(file: string, self: string | null): string[] {
  try {
    if (!existsSync(file)) return [];
    const folder = pathsOf(file).folder;
    if (!existsSync(folder) || /\.docx$/iu.test(file)) return closedWords(file, self);
    return filesUnder(folder)
      .filter((path) => path.endsWith(".md") && path !== GUIDE)
      .map((path) => readFileSync(join(folder, path), "utf8"));
  } catch {
    return [];
  }
}

/** A file of the session with the texts it gives. */
export interface Beside {
  readonly file: string;
  readonly texts: readonly string[];
}

/** The other files of the command's session, for a save of `file`, absolute, each with what it gives, read as it is asked for. */
function* eachBeside(file: string, env: NodeJS.ProcessEnv, self: string | null): Generator<Beside> {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  for (const f of id === null ? [] : sessionFiles(id, env)) if (f !== file) yield { file: f, texts: besideGiven(f, self) };
}

/** The same, all at once. */
export const besideFiles = (file: string, env: NodeJS.ProcessEnv): Beside[] => [...eachBeside(file, env, null)];

/** Of the dates a save wrote that its file gives nowhere, those no other file of the session gives: read only for some. */
export function notBeside(
  found: readonly Placed[],
  file: string,
  env: NodeJS.ProcessEnv,
  self: string | null = null,
): readonly Placed[] {
  if (found.length === 0) return found;
  let left = found;
  for (const { texts } of eachBeside(file, env, self)) {
    left = unsourcedDates(left, texts);
    if (left.length === 0) break;
  }
  return left;
}

/** A Word file as its save finds it. */
export interface WordGiven {
  /** Absolute. */
  readonly file: string;
  /** Its bytes before the save. */
  readonly was: Uint8Array | null;
  /**
   * As the session first laid it out, null once ao no longer keeps it, so a date an earlier save took out is still the
   * file's, and a pending change of the author the session writes as that the file held before it gives its date.
   */
  readonly seed: Uint8Array | null;
  /** Its folder as the save read it. */
  readonly base: ReadonlyMap<string, string>;
  /** The author the session writes as. */
  readonly self: string;
}

/** Of the words a Word save wrote, the dates no source gives; each source is read only for a date those before it lack. */
export function unsourcedInWord(added: readonly Placed[], w: WordGiven, env: NodeJS.ProcessEnv): readonly Placed[] {
  const folder = [...w.base].flatMap(([path, text]) => (path === GUIDE ? [] : [unstamped(text)]));
  let left = unsourcedDates(added, folder);
  if (left.length > 0 && w.was !== null) left = unsourcedDates(left, wordGiven(w.was, w.self));
  if (left.length > 0 && w.seed !== null) left = unsourcedDates(left, wordGiven(w.seed, null));
  return notBeside(left, w.file, env, w.self);
}
