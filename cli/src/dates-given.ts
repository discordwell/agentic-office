// The texts that give the dates a save may write, as dates-said.ts reads them. For a Word save: the folder the save
// read, less ao's guide and the day each ↳ line stamps on a change of the session's own, which is the session's clock;
// each comment's and pending change's date, which Word shows beside it, but one the session's author made since the
// file was first read, whose date is that clock's. For every save: what the other files of the command's Claude Code
// session give (sessions.ts), so a date taken from the list a deck was made from is named by no receipt: a file's
// folder while it is open, and a Word file's, a workbook's and a deck's words read from the file once it is closed. ao
// keeps no record of a file the session did not open, save or undo.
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

/** The other files of the command's session, for a save of `file`, absolute, each with what it gives. */
export function besideFiles(file: string, env: NodeJS.ProcessEnv, self: string | null = null): Beside[] {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  return id === null ? [] : sessionFiles(id, env).flatMap((f) => (f === file ? [] : [{ file: f, texts: besideGiven(f, self) }]));
}

/** What those files give, together. */
export const besideTexts = (file: string, env: NodeJS.ProcessEnv, self: string | null = null): string[] =>
  besideFiles(file, env, self).flatMap((f) => f.texts);

/** Of the dates a save wrote that its file gives nowhere, those no other file of the session gives: read only for some. */
export const notBeside = (found: readonly Placed[], file: string, env: NodeJS.ProcessEnv): readonly Placed[] =>
  found.length === 0 ? found : unsourcedDates(found, besideTexts(file, env));

/**
 * `file`: the Word file saved, absolute; `was`: its bytes before the save; `seed`: as the session first laid it out
 * (null once ao no longer keeps it), so a date an earlier save took out is still the file's, and a pending change of
 * the author the session writes as that the file held before it gives its date; `base`: its folder as the save read
 * it; `self`: the author the session writes as.
 */
export function givenTexts(
  file: string,
  was: Uint8Array | null,
  seed: Uint8Array | null,
  base: ReadonlyMap<string, string>,
  self: string,
  env: NodeJS.ProcessEnv,
): string[] {
  return [
    ...[...base].flatMap(([path, text]) => (path === GUIDE ? [] : [unstamped(text)])),
    ...(was === null ? [] : wordGiven(was, self)),
    ...(seed === null ? [] : wordGiven(seed, null)),
    ...besideTexts(file, env, self),
  ];
}
